using System.Buffers;
using System.Buffers.Binary;
using System.IO.Compression;
using System.IO.MemoryMappedFiles;
using System.Runtime.CompilerServices;
using System.Text;

namespace XivExdUnpacker.src.Core;

internal readonly record struct SqPackEntryMeta(uint RawDataField, int RawFileSize, ulong ContentToken);

internal sealed unsafe class FastExdPack : IDisposable
{
    private static readonly uint[] Crc32Table = BuildCrc32Table();

    private readonly Dictionary<ulong, uint> _index;
    private readonly MemoryMappedFile[] _mmfs;
    private readonly MemoryMappedViewAccessor[] _views;
    private readonly byte*[] _ptrs;
    private readonly long[] _lengths;
    private readonly long _packStamp;
    private bool _disposed;

    public string SqPackDir { get; }
    public long PackStamp => _packStamp;
    public IReadOnlyList<string> SheetNames { get; }

    private FastExdPack(
        string sqPackDir,
        Dictionary<ulong, uint> index,
        MemoryMappedFile[] mmfs,
        MemoryMappedViewAccessor[] views,
        byte*[] ptrs,
        long[] lengths,
        long packStamp,
        List<string> sheetNames
    )
    {
        SqPackDir = sqPackDir;
        _index = index;
        _mmfs = mmfs;
        _views = views;
        _ptrs = ptrs;
        _lengths = lengths;
        _packStamp = packStamp;
        SheetNames = sheetNames;
    }

    public static FastExdPack Open(string sqPackDir)
    {
        var ffxivDir = Path.Combine(sqPackDir, "ffxiv");
        if (!Directory.Exists(ffxivDir))
            throw new DirectoryNotFoundException($"SqPack ffxiv directory not found: {ffxivDir}");

        string indexPath = Path.Combine(ffxivDir, "0a0000.win32.index");
        string platform = "win32";
        if (!File.Exists(indexPath))
        {
            var found = Directory
                .GetFiles(ffxivDir, "0a0000.*.index")
                .FirstOrDefault();
            if (found == null)
                throw new FileNotFoundException($"0a0000 index file not found in {ffxivDir}");
            indexPath = found;
            var fileName = Path.GetFileName(found);
            // 0a0000.<platform>.index
            int firstDot = fileName.IndexOf('.');
            int lastDot = fileName.LastIndexOf('.');
            if (firstDot >= 0 && lastDot > firstDot)
                platform = fileName[(firstDot + 1)..lastDot];
        }

        var indexInfo = new FileInfo(indexPath);
        ulong packHash = 14695981039346656037UL;
        packHash = (packHash ^ (ulong)indexInfo.Length) * 1099511628211UL;
        packHash = (packHash ^ (ulong)indexInfo.LastWriteTimeUtc.Ticks) * 1099511628211UL;

        var indexBytes = File.ReadAllBytes(indexPath);
        if (indexBytes.Length < 0x460)
            throw new InvalidDataException($"Invalid SqPack index header: {indexPath}");

        int sqpackHeaderSize = BinaryPrimitives.ReadInt32LittleEndian(indexBytes.AsSpan(0x0C, 4));
        int indexDataOffset = BinaryPrimitives.ReadInt32LittleEndian(
            indexBytes.AsSpan(sqpackHeaderSize + 0x08, 4)
        );
        int indexDataSize = BinaryPrimitives.ReadInt32LittleEndian(
            indexBytes.AsSpan(sqpackHeaderSize + 0x0C, 4)
        );
        int numDatFiles = BinaryPrimitives.ReadInt32LittleEndian(
            indexBytes.AsSpan(sqpackHeaderSize + 0x50, 4)
        );
        if (numDatFiles <= 0)
            numDatFiles = 1;

        int entryCount = indexDataSize / 16;
        var dict = new Dictionary<ulong, uint>(entryCount);
        var span = indexBytes.AsSpan(indexDataOffset, indexDataSize);
        for (int i = 0; i < entryCount; i++)
        {
            int off = i * 16;
            ulong hash = BinaryPrimitives.ReadUInt64LittleEndian(span.Slice(off, 8));
            uint data = BinaryPrimitives.ReadUInt32LittleEndian(span.Slice(off + 8, 4));
            dict[hash] = data;
        }

        var mmfs = new MemoryMappedFile[numDatFiles];
        var views = new MemoryMappedViewAccessor[numDatFiles];
        var ptrs = new byte*[numDatFiles];
        var lengths = new long[numDatFiles];

        try
        {
            for (int i = 0; i < numDatFiles; i++)
            {
                var datPath = Path.Combine(ffxivDir, $"0a0000.{platform}.dat{i}");
                var fi = new FileInfo(datPath);
                lengths[i] = fi.Length;
                packHash = (packHash ^ (ulong)fi.Length) * 1099511628211UL;
                packHash = (packHash ^ (ulong)fi.LastWriteTimeUtc.Ticks) * 1099511628211UL;

                mmfs[i] = MemoryMappedFile.CreateFromFile(
                    datPath,
                    FileMode.Open,
                    null,
                    0,
                    MemoryMappedFileAccess.Read
                );
                views[i] = mmfs[i].CreateViewAccessor(0, fi.Length, MemoryMappedFileAccess.Read);
                byte* p = null;
                views[i].SafeMemoryMappedViewHandle.AcquirePointer(ref p);
                ptrs[i] = p + views[i].PointerOffset;
            }
        }
        catch
        {
            for (int i = 0; i < numDatFiles; i++)
            {
                if (ptrs[i] != null)
                    views[i]?.SafeMemoryMappedViewHandle.ReleasePointer();
                views[i]?.Dispose();
                mmfs[i]?.Dispose();
            }
            throw;
        }

        long packStamp = unchecked((long)packHash);
        var pack = new FastExdPack(
            sqPackDir,
            dict,
            mmfs,
            views,
            ptrs,
            lengths,
            packStamp,
            []
        );

        var sheets = pack.LoadSheetNames();
        return new FastExdPack(
            sqPackDir,
            dict,
            mmfs,
            views,
            ptrs,
            lengths,
            packStamp,
            sheets
        );
    }

    private List<string> LoadSheetNames()
    {
        var list = new List<string>(8192);
        if (!TryReadFilePooled("exd/root.exl".AsSpan(), out var rented, out int len))
            return list;

        try
        {
            var span = rented.AsSpan(0, len);
            // 跳过首行头 "EXLT,2"
            int lineStart = span.IndexOf((byte)'\n');
            if (lineStart < 0)
                return list;
            lineStart++;

            while (lineStart < span.Length)
            {
                int nl = span[lineStart..].IndexOf((byte)'\n');
                var line = nl < 0 ? span[lineStart..] : span.Slice(lineStart, nl);
                if (line.Length > 0 && line[^1] == (byte)'\r')
                    line = line[..^1];

                int comma = line.IndexOf((byte)',');
                if (comma > 0)
                    list.Add(Encoding.UTF8.GetString(line[..comma]));

                if (nl < 0)
                    break;
                lineStart += nl + 1;
            }
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(rented);
        }

        return list;
    }

    public bool TryGetEntryMeta(ReadOnlySpan<char> path, out SqPackEntryMeta meta)
    {
        meta = default;
        if (!TryLookup(path, out uint data))
            return false;

        int datId = (int)((data & 0xEu) >> 1);
        long fileOffset = (long)((ulong)(data & ~0xFu) << 3);
        if ((uint)datId >= (uint)_ptrs.Length || fileOffset < 0 || fileOffset + 24 > _lengths[datId])
            return false;

        byte* filePtr = _ptrs[datId] + fileOffset;
        uint fileType = *(uint*)(filePtr + 0x04);
        if (fileType != 2)
            return false;

        int rawFileSize = *(int*)(filePtr + 0x08);
        uint headerSize = *(uint*)(filePtr + 0x00);
        uint blockCount = *(uint*)(filePtr + 0x14);
        ulong token = ((ulong)data << 32) ^ ((ulong)(uint)rawFileSize << 8) ^ (headerSize ^ blockCount);
        meta = new SqPackEntryMeta(data, rawFileSize, token);
        return true;
    }

    public bool TryReadFilePooled(ReadOnlySpan<char> path, out byte[] rentedBuffer, out int length)
    {
        rentedBuffer = [];
        length = 0;

        if (!TryLookup(path, out uint data))
            return false;

        int datId = (int)((data & 0xEu) >> 1);
        long fileOffset = (long)((ulong)(data & ~0xFu) << 3);
        if ((uint)datId >= (uint)_ptrs.Length || fileOffset < 0 || fileOffset + 24 > _lengths[datId])
            return false;

        long datLen = _lengths[datId];
        byte* basePtr = _ptrs[datId];
        byte* filePtr = basePtr + fileOffset;

        uint headerSize = *(uint*)(filePtr + 0x00);
        uint fileType = *(uint*)(filePtr + 0x04);
        if (fileType != 2)
            return false;

        int rawFileSize = *(int*)(filePtr + 0x08);
        int blockCount = *(int*)(filePtr + 0x14);
        if (rawFileSize < 0 || blockCount < 0 || fileOffset + headerSize > datLen)
            return false;

        if (rawFileSize == 0)
        {
            rentedBuffer = ArrayPool<byte>.Shared.Rent(1);
            length = 0;
            return true;
        }

        byte[] buf = ArrayPool<byte>.Shared.Rent(rawFileSize);
        try
        {
            int outPos = 0;
            byte* blockTable = filePtr + 0x18;
            byte* dataBase = filePtr + headerSize;

            for (int b = 0; b < blockCount; b++)
            {
                uint blkOff = *(uint*)(blockTable + b * 8);
                long absBlkPos = fileOffset + headerSize + blkOff;
                if (absBlkPos + 16 > datLen)
                    throw new InvalidDataException("SqPack block header out of bounds");

                byte* blkPtr = dataBase + blkOff;
                uint blkHeaderSize = *(uint*)(blkPtr + 0x00);
                uint compLen = *(uint*)(blkPtr + 0x08);
                int uncompLen = *(int*)(blkPtr + 0x0C);

                if (uncompLen < 0 || outPos + uncompLen > rawFileSize)
                    throw new InvalidDataException("SqPack block uncompressed length overflow");

                if (compLen == 32000)
                {
                    if (absBlkPos + blkHeaderSize + uncompLen > datLen)
                        throw new InvalidDataException("SqPack raw block out of bounds");
                    new ReadOnlySpan<byte>(blkPtr + blkHeaderSize, uncompLen).CopyTo(
                        buf.AsSpan(outPos, uncompLen)
                    );
                }
                else
                {
                    if (absBlkPos + blkHeaderSize + compLen > datLen)
                        throw new InvalidDataException("SqPack compressed block out of bounds");

                    using var ums = new UnmanagedMemoryStream(blkPtr + blkHeaderSize, compLen);
                    using var deflate = new DeflateStream(ums, CompressionMode.Decompress, leaveOpen: true);
                    int readTotal = 0;
                    while (readTotal < uncompLen)
                    {
                        int r = deflate.Read(buf, outPos + readTotal, uncompLen - readTotal);
                        if (r == 0)
                            break;
                        readTotal += r;
                    }
                }

                outPos += uncompLen;
            }

            rentedBuffer = buf;
            length = outPos;
            return true;
        }
        catch
        {
            ArrayPool<byte>.Shared.Return(buf);
            throw;
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private bool TryLookup(ReadOnlySpan<char> path, out uint data)
    {
        int lastSlash = path.LastIndexOf('/');
        if (lastSlash <= 0 || lastSlash >= path.Length - 1)
        {
            data = 0;
            return false;
        }

        uint folderHash = ComputeLowerAsciiCrc32(path[..lastSlash]);
        uint fileHash = ComputeLowerAsciiCrc32(path[(lastSlash + 1)..]);
        ulong key = ((ulong)folderHash << 32) | fileHash;
        return _index.TryGetValue(key, out data);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static uint ComputeLowerAsciiCrc32(ReadOnlySpan<char> chars)
    {
        var table = Crc32Table;
        uint crc = 0xFFFFFFFFu;
        for (int i = 0; i < chars.Length; i++)
        {
            char c = chars[i];
            if ((uint)(c - 'A') <= ('Z' - 'A'))
                c = (char)(c | 0x20);
            crc = table[(byte)(crc ^ (byte)c)] ^ (crc >> 8);
        }
        return crc;
    }

    private static uint[] BuildCrc32Table()
    {
        var table = new uint[256];
        for (uint i = 0; i < 256; i++)
        {
            uint c = i;
            for (int k = 0; k < 8; k++)
                c = (c & 1) != 0 ? (0xEDB88320u ^ (c >> 1)) : (c >> 1);
            table[i] = c;
        }
        return table;
    }

    public void Dispose()
    {
        if (_disposed)
            return;
        _disposed = true;

        for (int i = 0; i < _views.Length; i++)
        {
            if (_ptrs[i] != null)
                _views[i].SafeMemoryMappedViewHandle.ReleasePointer();
            _views[i].Dispose();
            _mmfs[i].Dispose();
        }
    }
}
