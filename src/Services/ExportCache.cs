using System.Security.Cryptography;
using System.Text;

namespace XivExdUnpacker.src.Services;

internal readonly record struct CsvFileStamp(long Size, long LastWriteTicks);

internal sealed class ExportManifest
{
    private const uint Magic = 0x4558444D; // "EXDM"
    private const int FormatVersion = 1;

    public long PackStamp { get; init; }
    public long SchemaFingerprint { get; init; }
    public int OptionsMask { get; init; }
    public Dictionary<string, CsvFileStamp> Entries { get; init; } = new(StorageHelper.PathComparer);

    public static string GetManifestPath(string outputDir)
    {
        var cacheDir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "cache");
        var normalized = Path.GetFullPath(outputDir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        if (!OperatingSystem.IsLinux())
            normalized = normalized.ToLowerInvariant();
        var hash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(normalized)))[..16];
        return Path.Combine(cacheDir, $"{hash}.manifest.bin");
    }

    public static ExportManifest? TryLoad(
        string outputDir,
        long expectedPackStamp,
        long expectedSchemaFingerprint,
        int expectedOptionsMask
    )
    {
        var path = GetManifestPath(outputDir);
        if (!File.Exists(path))
            return null;

        try
        {
            var raw = File.ReadAllBytes(path);
            using var ms = new MemoryStream(raw, writable: false);
            using var br = new BinaryReader(ms, Encoding.UTF8);

            if (br.ReadUInt32() != Magic || br.ReadInt32() != FormatVersion)
                return null;

            long packStamp = br.ReadInt64();
            long schemaFp = br.ReadInt64();
            int optionsMask = br.ReadInt32();
            if (
                packStamp != expectedPackStamp
                || schemaFp != expectedSchemaFingerprint
                || optionsMask != expectedOptionsMask
            )
            {
                return null;
            }

            int count = br.ReadInt32();
            var entries = new Dictionary<string, CsvFileStamp>(count, StorageHelper.PathComparer);
            for (int i = 0; i < count; i++)
            {
                string sheet = br.ReadString();
                long size = br.ReadInt64();
                long ticks = br.ReadInt64();
                entries[sheet] = new CsvFileStamp(size, ticks);
            }

            return new ExportManifest
            {
                PackStamp = packStamp,
                SchemaFingerprint = schemaFp,
                OptionsMask = optionsMask,
                Entries = entries,
            };
        }
        catch
        {
            return null;
        }
    }

    public static void TrySave(
        string outputDir,
        long packStamp,
        long schemaFingerprint,
        int optionsMask,
        IReadOnlyDictionary<string, CsvFileStamp> entries
    )
    {
        try
        {
            var path = GetManifestPath(outputDir);
            var dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir))
                Directory.CreateDirectory(dir);

            var tmp = path + ".tmp";
            using (var fs = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None, 65536))
            using (var bw = new BinaryWriter(fs, Encoding.UTF8))
            {
                bw.Write(Magic);
                bw.Write(FormatVersion);
                bw.Write(packStamp);
                bw.Write(schemaFingerprint);
                bw.Write(optionsMask);
                bw.Write(entries.Count);
                foreach (var kvp in entries)
                {
                    bw.Write(kvp.Key);
                    bw.Write(kvp.Value.Size);
                    bw.Write(kvp.Value.LastWriteTicks);
                }
            }
            File.Move(tmp, path, overwrite: true);
        }
        catch
        {
            // Ignore manifest save failures; next run simply falls back to normal check
        }
    }
}
