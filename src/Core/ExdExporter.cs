using System.Buffers;
using System.Buffers.Binary;
using System.Runtime.CompilerServices;
using Lumina;
using Lumina.Data;
using Lumina.Data.Files;
using Lumina.Data.Files.Excel;
using Lumina.Data.Structs.Excel;
using XivExdUnpacker.Decoders;
using XivExdUnpacker.src.I18n;
using XivExdUnpacker.src.Models;
using XivExdUnpacker.src.Services;

namespace XivExdUnpacker.src.Core;

public record CellReadError(
    string SheetName,
    string RowId,
    ushort ColumnOffset,
    string ColumnType,
    string Message
);

internal sealed class SheetLayout
{
    public ExcelHeaderFile? HeaderFile { get; init; }
    public required byte[] HeaderCsvBytes { get; init; }
    public required ExcelColumnDefinition[] Columns { get; init; }
    public required uint[] PageStartIds { get; init; }
    public required Language[] Languages { get; init; }
    public required ushort DataOffset { get; init; }
    public required ExcelVariant Variant { get; init; }
}

public class ExdExporter(bool useHexcode = true, bool includeOffset = true)
{
    private readonly bool _useHexcode = useHexcode;
    private readonly bool _includeOffset = includeOffset;

    [ThreadStatic]
    private static Utf8CsvBuffer? t_singleBuffer;

    public void ExportSheet(
        GameData lumina,
        string sheetName,
        string outputDir,
        Language language,
        ExdSchema? schema,
        Action<CellReadError>? onCellError = null
    )
    {
        var layout = LoadLayout(lumina, sheetName, schema);
        var actualLanguage = ResolveLanguage(layout.Languages, language);

        var buffer = t_singleBuffer ??= new Utf8CsvBuffer();
        buffer.Reset();
        ExportToBuffer(lumina, sheetName, actualLanguage, layout, buffer, onCellError);

        var outputPath = Path.Combine(
            outputDir,
            sheetName.Replace('/', Path.DirectorySeparatorChar) + ".csv"
        );
        StorageHelper.WriteFileDirect(outputPath, buffer.WrittenSpan);
    }

    internal static Language ResolveLanguage(ExcelHeaderFile headerFile, Language preferred) =>
        ResolveLanguage(headerFile.Languages, preferred);

    internal static Language ResolveLanguage(ReadOnlySpan<Language> languages, Language preferred)
    {
        bool hasPreferred = false;
        bool hasEnglish = false;
        for (int i = 0; i < languages.Length; i++)
        {
            var lang = languages[i];
            if (lang == Language.None)
                return Language.None;
            if (lang == preferred)
                hasPreferred = true;
            else if (lang == Language.English)
                hasEnglish = true;
        }
        if (hasPreferred)
            return preferred;
        if (hasEnglish)
            return Language.English;
        return languages.Length > 0 ? languages[0] : Language.None;
    }

    internal SheetLayout LoadLayoutFast(FastExdPack pack, string sheetName, ExdSchema? schema)
    {
        Span<char> pathBuf = stackalloc char[256];
        int needed = 4 + sheetName.Length + 4;
        bool ok;
        byte[] exhBuf;
        int exhLen;
        if (needed <= pathBuf.Length)
        {
            "exd/".AsSpan().CopyTo(pathBuf);
            sheetName.AsSpan().CopyTo(pathBuf[4..]);
            ".exh".AsSpan().CopyTo(pathBuf[(4 + sheetName.Length)..]);
            ok = pack.TryReadFilePooled(pathBuf[..needed], out exhBuf, out exhLen);
        }
        else
        {
            ok = pack.TryReadFilePooled($"exd/{sheetName}.exh".AsSpan(), out exhBuf, out exhLen);
        }

        if (!ok)
            throw new Exception(Localizer.T(MsgKey.ExhReadFailed));

        try
        {
            var span = exhBuf.AsSpan(0, exhLen);
            if (span.Length < 0x20)
                throw new Exception(Localizer.T(MsgKey.ExhReadFailed));

            ushort dataOffset = BinaryPrimitives.ReadUInt16BigEndian(span.Slice(0x06, 2));
            ushort colCount = BinaryPrimitives.ReadUInt16BigEndian(span.Slice(0x08, 2));
            ushort pageCount = BinaryPrimitives.ReadUInt16BigEndian(span.Slice(0x0A, 2));
            ushort langCount = BinaryPrimitives.ReadUInt16BigEndian(span.Slice(0x0C, 2));
            var variant = (ExcelVariant)span[0x11];

            var columns = new ExcelColumnDefinition[colCount];
            int pos = 0x20;
            for (int i = 0; i < colCount; i++)
            {
                columns[i] = new ExcelColumnDefinition
                {
                    Type = (ExcelColumnDataType)BinaryPrimitives.ReadUInt16BigEndian(span.Slice(pos, 2)),
                    Offset = BinaryPrimitives.ReadUInt16BigEndian(span.Slice(pos + 2, 2)),
                };
                pos += 4;
            }

            var pageStartIds = new uint[pageCount];
            for (int i = 0; i < pageCount; i++)
            {
                pageStartIds[i] = BinaryPrimitives.ReadUInt32BigEndian(span.Slice(pos, 4));
                pos += 8;
            }

            var languages = new Language[langCount];
            for (int i = 0; i < langCount; i++)
            {
                languages[i] = (Language)span[pos];
                pos += 2;
            }

            var headerCsvBytes = BuildHeaderCsvBytes(columns, schema);
            return new SheetLayout
            {
                HeaderFile = null,
                HeaderCsvBytes = headerCsvBytes,
                Columns = columns,
                PageStartIds = pageStartIds,
                Languages = languages,
                DataOffset = dataOffset,
                Variant = variant,
            };
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(exhBuf);
        }
    }

    internal SheetLayout LoadLayout(GameData lumina, string sheetName, ExdSchema? schema)
    {
        var headerFile =
            lumina.GetFile<ExcelHeaderFile>($"exd/{sheetName}.exh")
            ?? throw new Exception(Localizer.T(MsgKey.ExhReadFailed));

        var columns = headerFile.ColumnDefinitions;
        var pages = headerFile.DataPages;
        var pageStartIds = new uint[pages.Length];
        for (int i = 0; i < pages.Length; i++)
            pageStartIds[i] = pages[i].StartId;

        return new SheetLayout
        {
            HeaderFile = headerFile,
            HeaderCsvBytes = BuildHeaderCsvBytes(columns, schema),
            Columns = columns,
            PageStartIds = pageStartIds,
            Languages = headerFile.Languages,
            DataOffset = headerFile.Header.DataOffset,
            Variant = headerFile.Header.Variant,
        };
    }

    private byte[] BuildHeaderCsvBytes(ExcelColumnDefinition[] columns, ExdSchema? schema)
    {
        int colCount = columns.Length;

        string[]? namesByOrig = null;
        if (schema?.Fields != null && schema.Fields.Count > 0)
        {
            // 按偏移量稳定排序后与 Schema 字段顺序对齐，再还原到原始列索引
            Span<ulong> sortKeys = colCount <= 256 ? stackalloc ulong[colCount] : new ulong[colCount];
            for (int i = 0; i < colCount; i++)
                sortKeys[i] = ((ulong)columns[i].Offset << 32) | (uint)i;
            sortKeys.Sort();

            var expanded = ExpandSchemaFields(schema.Fields);
            namesByOrig = new string[colCount];
            for (int sortedIdx = 0; sortedIdx < colCount; sortedIdx++)
            {
                int origIdx = (int)(uint)sortKeys[sortedIdx];
                namesByOrig[origIdx] =
                    sortedIdx < expanded.Count ? expanded[sortedIdx] : $"Unknown{sortedIdx}";
            }
        }

        var headerBuf = t_singleBuffer ??= new Utf8CsvBuffer();
        headerBuf.Reset();

        headerBuf.WriteBom();
        headerBuf.Write("key"u8);
        for (int i = 0; i < colCount; i++)
        {
            headerBuf.WriteByte((byte)',');
            headerBuf.WriteInt32(i);
        }
        headerBuf.WriteNewLine();

        headerBuf.WriteByte((byte)'#');
        for (int i = 0; i < colCount; i++)
        {
            headerBuf.WriteByte((byte)',');
            if (namesByOrig != null)
            {
                var name = namesByOrig[i];
                if (!name.StartsWith("Unknown", StringComparison.OrdinalIgnoreCase))
                    headerBuf.WriteCsvEscapedString(name);
            }
        }
        headerBuf.WriteNewLine();

        if (_includeOffset)
        {
            headerBuf.Write("offset"u8);
            for (int i = 0; i < colCount; i++)
            {
                headerBuf.WriteByte((byte)',');
                headerBuf.WriteUInt32(columns[i].Offset);
            }
            headerBuf.WriteNewLine();
        }

        headerBuf.Write("Int32"u8);
        for (int i = 0; i < colCount; i++)
        {
            headerBuf.WriteByte((byte)',');
            headerBuf.WriteColumnType(columns[i].Type);
        }
        headerBuf.WriteNewLine();

        return headerBuf.WrittenSpan.ToArray();
    }

    internal void ExportToBufferFast(
        FastExdPack pack,
        string sheetName,
        Language actualLanguage,
        SheetLayout layout,
        Utf8CsvBuffer buffer,
        Action<CellReadError>? onCellError = null
    )
    {
        buffer.Write(layout.HeaderCsvBytes);

        var columns = layout.Columns;
        int colCount = columns.Length;
        ushort dataOffset = layout.DataOffset;
        bool isSubrow = layout.Variant == ExcelVariant.Subrows;
        string? langStr =
            actualLanguage == Language.None ? null : LanguageUtil.GetLanguageStr(actualLanguage);
        bool skipErrorReport = sheetName is "CustomTalkDefineClient" or "QuestDefineClient";

        Span<char> pathBuf = stackalloc char[256];
        var pages = layout.PageStartIds;
        for (int p = 0; p < pages.Length; p++)
        {
            uint startId = pages[p];
            ReadOnlySpan<char> pathSpan = FormatExdPath(sheetName, startId, langStr, pathBuf);

            if (!pack.TryReadFilePooled(pathSpan, out var data, out int exdLen))
                continue;

            try
            {
                var span = data.AsSpan(0, exdLen);
                if (span.Length < 0x20)
                    continue;

                int indexSize = BinaryPrimitives.ReadInt32BigEndian(span.Slice(0x08, 4));
                int rowCount = indexSize / 8;
                int indexEnd = 0x20 + rowCount * 8;
                if (indexEnd > span.Length)
                    rowCount = Math.Max(0, (span.Length - 0x20) / 8);

                for (int r = 0; r < rowCount; r++)
                {
                    int entryOff = 0x20 + r * 8;
                    uint rowId = BinaryPrimitives.ReadUInt32BigEndian(span.Slice(entryOff, 4));
                    uint rowOffset = BinaryPrimitives.ReadUInt32BigEndian(span.Slice(entryOff + 4, 4));
                    int rowDataStart = (int)(rowOffset + 6);

                    if (isSubrow)
                    {
                        ushort subrowCount = BinaryPrimitives.ReadUInt16BigEndian(
                            span.Slice((int)(rowOffset + 4), 2)
                        );
                        for (ushort subrowId = 0; subrowId < subrowCount; subrowId++)
                        {
                            buffer.WriteUInt32(rowId);
                            buffer.WriteByte((byte)'.');
                            buffer.WriteUInt32(subrowId);

                            int subrowDataStart = rowDataStart + subrowId * (dataOffset + 2) + 2;
                            for (int c = 0; c < colCount; c++)
                            {
                                buffer.WriteByte((byte)',');
                                WriteColumnValue(
                                    buffer,
                                    sheetName,
                                    rowId,
                                    subrowId,
                                    span,
                                    data,
                                    subrowDataStart,
                                    columns[c],
                                    dataOffset,
                                    skipErrorReport,
                                    onCellError
                                );
                            }
                            buffer.WriteNewLine();
                        }
                    }
                    else
                    {
                        buffer.WriteUInt32(rowId);

                        for (int c = 0; c < colCount; c++)
                        {
                            buffer.WriteByte((byte)',');
                            WriteColumnValue(
                                buffer,
                                sheetName,
                                rowId,
                                -1,
                                span,
                                data,
                                rowDataStart,
                                columns[c],
                                dataOffset,
                                skipErrorReport,
                                onCellError
                            );
                        }
                        buffer.WriteNewLine();
                    }
                }
            }
            finally
            {
                ArrayPool<byte>.Shared.Return(data);
            }
        }
    }

    internal static ReadOnlySpan<char> FormatExdPath(
        string sheetName,
        uint startId,
        string? langStr,
        Span<char> stackBuf
    )
    {
        int langExtra = langStr != null ? 1 + langStr.Length : 0;
        int maxLen = 4 + sheetName.Length + 1 + 10 + langExtra + 4;
        if (maxLen > stackBuf.Length)
        {
            return (
                langStr == null
                    ? $"exd/{sheetName}_{startId}.exd"
                    : $"exd/{sheetName}_{startId}_{langStr}.exd"
            ).AsSpan();
        }

        int pos = 0;
        "exd/".AsSpan().CopyTo(stackBuf);
        pos += 4;
        sheetName.AsSpan().CopyTo(stackBuf[pos..]);
        pos += sheetName.Length;
        stackBuf[pos++] = '_';
        startId.TryFormat(stackBuf[pos..], out int idLen);
        pos += idLen;
        if (langStr != null)
        {
            stackBuf[pos++] = '_';
            langStr.AsSpan().CopyTo(stackBuf[pos..]);
            pos += langStr.Length;
        }
        ".exd".AsSpan().CopyTo(stackBuf[pos..]);
        pos += 4;
        return stackBuf[..pos];
    }

    internal void ExportToBuffer(
        GameData lumina,
        string sheetName,
        Language actualLanguage,
        SheetLayout layout,
        Utf8CsvBuffer buffer,
        Action<CellReadError>? onCellError = null
    )
    {
        buffer.Write(layout.HeaderCsvBytes);

        var columns = layout.Columns;
        int colCount = columns.Length;
        ushort dataOffset = layout.DataOffset;
        bool isSubrow = layout.Variant == ExcelVariant.Subrows;
        string? langStr =
            actualLanguage == Language.None ? null : LanguageUtil.GetLanguageStr(actualLanguage);
        bool skipErrorReport = sheetName is "CustomTalkDefineClient" or "QuestDefineClient";

        foreach (var startId in layout.PageStartIds)
        {
            string exdPath =
                langStr == null
                    ? $"exd/{sheetName}_{startId}.exd"
                    : $"exd/{sheetName}_{startId}_{langStr}.exd";

            var exdFile = lumina.GetFile<ExcelDataFile>(exdPath);
            if (exdFile == null)
                continue;

            var data = exdFile.Data;
            var span = data.AsSpan();

            foreach (var rowKvp in exdFile.RowData)
            {
                uint rowId = rowKvp.Key;
                int rowDataStart = (int)(rowKvp.Value.Offset + 6);

                if (isSubrow)
                {
                    ushort subrowCount = BinaryPrimitives.ReadUInt16BigEndian(
                        span.Slice((int)(rowKvp.Value.Offset + 4), 2)
                    );
                    for (ushort subrowId = 0; subrowId < subrowCount; subrowId++)
                    {
                        buffer.WriteFormattable(rowId);
                        buffer.WriteByte((byte)'.');
                        buffer.WriteFormattable(subrowId);

                        int subrowDataStart = rowDataStart + subrowId * (dataOffset + 2) + 2;
                        for (int c = 0; c < colCount; c++)
                        {
                            buffer.WriteByte((byte)',');
                            WriteColumnValue(
                                buffer,
                                sheetName,
                                rowId,
                                subrowId,
                                span,
                                data,
                                subrowDataStart,
                                columns[c],
                                dataOffset,
                                skipErrorReport,
                                onCellError
                            );
                        }
                        buffer.WriteNewLine();
                    }
                }
                else
                {
                    buffer.WriteFormattable(rowId);

                    for (int c = 0; c < colCount; c++)
                    {
                        buffer.WriteByte((byte)',');
                        WriteColumnValue(
                            buffer,
                            sheetName,
                            rowId,
                            -1,
                            span,
                            data,
                            rowDataStart,
                            columns[c],
                            dataOffset,
                            skipErrorReport,
                            onCellError
                        );
                    }
                    buffer.WriteNewLine();
                }
            }
        }
    }

    private static List<string> ExpandSchemaFields(List<SchemaField> fields)
    {
        var expanded = new List<string>(fields.Count);
        foreach (var field in fields)
        {
            if (field.Type == "array" && field.Count > 0)
            {
                if (field.Fields != null && field.Fields.Count > 0)
                {
                    for (int i = 0; i < field.Count; i++)
                    {
                        for (int j = 0; j < field.Fields.Count; j++)
                        {
                            var subField = field.Fields[j];
                            expanded.Add(
                                field.Fields.Count == 1
                                    ? $"{field.Name}[{i}]"
                                    : $"{field.Name}[{i}].{subField.Name ?? $"Field{j}"}"
                            );
                        }
                    }
                }
                else
                {
                    for (int i = 0; i < field.Count; i++)
                        expanded.Add($"{field.Name}[{i}]");
                }
            }
            else
            {
                expanded.Add(field.Name ?? $"Unknown{expanded.Count}");
            }
        }
        return expanded;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private void WriteColumnValue(
        Utf8CsvBuffer buffer,
        string sheetName,
        uint rowId,
        int subrowId,
        ReadOnlySpan<byte> span,
        byte[] data,
        int rowDataStart,
        ExcelColumnDefinition column,
        ushort headerDataOffset,
        bool skipErrorReport,
        Action<CellReadError>? onCellError
    )
    {
        int offset = rowDataStart + column.Offset;
        try
        {
            switch (column.Type)
            {
                case ExcelColumnDataType.String:
                {
                    int stringOffset = BinaryPrimitives.ReadInt32BigEndian(span.Slice(offset, 4));
                    if (stringOffset < 0)
                    {
                        buffer.Write("\"\""u8);
                        return;
                    }

                    int absoluteOffset = rowDataStart + headerDataOffset + stringOffset;
                    if ((uint)absoluteOffset >= (uint)span.Length)
                    {
                        buffer.Write("\"\""u8);
                        return;
                    }

                    int length = span[absoluteOffset..].IndexOf((byte)0);
                    if (length < 0)
                        length = span.Length - absoluteOffset;
                    if (length == 0)
                    {
                        buffer.Write("\"\""u8);
                        return;
                    }

                    if (_useHexcode)
                        SeStringDecoder.WriteHexcodeCsvField(buffer, data, absoluteOffset, length);
                    else
                        SeStringDecoder.WriteReadableCsvField(buffer, data, absoluteOffset, length);
                    return;
                }
                case ExcelColumnDataType.Bool:
                    buffer.Write(span[offset] != 0 ? "True"u8 : "False"u8);
                    return;
                case ExcelColumnDataType.Int8:
                    buffer.WriteInt8((sbyte)span[offset]);
                    return;
                case ExcelColumnDataType.UInt8:
                    buffer.WriteUInt8(span[offset]);
                    return;
                case ExcelColumnDataType.Int16:
                    buffer.WriteInt32(BinaryPrimitives.ReadInt16BigEndian(span.Slice(offset, 2)));
                    return;
                case ExcelColumnDataType.UInt16:
                    buffer.WriteUInt32(BinaryPrimitives.ReadUInt16BigEndian(span.Slice(offset, 2)));
                    return;
                case ExcelColumnDataType.Int32:
                    buffer.WriteInt32(BinaryPrimitives.ReadInt32BigEndian(span.Slice(offset, 4)));
                    return;
                case ExcelColumnDataType.UInt32:
                    buffer.WriteUInt32(BinaryPrimitives.ReadUInt32BigEndian(span.Slice(offset, 4)));
                    return;
                case ExcelColumnDataType.Float32:
                    buffer.WriteFormattable(
                        BitConverter.Int32BitsToSingle(
                            BinaryPrimitives.ReadInt32BigEndian(span.Slice(offset, 4))
                        )
                    );
                    return;
                case ExcelColumnDataType.Int64:
                    buffer.WriteFormattable(BinaryPrimitives.ReadInt64BigEndian(span.Slice(offset, 8)));
                    return;
                case ExcelColumnDataType.UInt64:
                    buffer.WriteFormattable(BinaryPrimitives.ReadUInt64BigEndian(span.Slice(offset, 8)));
                    return;
                case >= ExcelColumnDataType.PackedBool0 and <= ExcelColumnDataType.PackedBool7:
                    buffer.Write(
                        (span[offset] & (1 << (column.Type - ExcelColumnDataType.PackedBool0))) != 0
                            ? "True"u8
                            : "False"u8
                    );
                    return;
                default:
                    buffer.WriteString($"<unknown:{column.Type}>");
                    return;
            }
        }
        catch (Exception ex)
        {
            if (skipErrorReport)
                return;

            string fullRowId = subrowId >= 0 ? $"{rowId}.{subrowId}" : rowId.ToString();
            onCellError?.Invoke(
                new CellReadError(
                    sheetName,
                    fullRowId,
                    column.Offset,
                    column.Type.ToString(),
                    ex.Message
                )
            );
        }
    }
}
