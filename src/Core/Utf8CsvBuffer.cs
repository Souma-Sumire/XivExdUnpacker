using System.Buffers;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using Lumina.Data.Structs.Excel;

namespace XivExdUnpacker.src.Core;

public sealed class Utf8CsvBuffer
{
    private const int InitialCapacity = 65536;
    private const int MaxRetainedCapacity = 2 * 1024 * 1024;

    private static readonly byte[] NewLineBytes = Encoding.UTF8.GetBytes(Environment.NewLine);
    private static readonly SearchValues<char> CsvEscapeChars = SearchValues.Create(",\"\n\r");
    private static ReadOnlySpan<byte> HexDigits => "0123456789ABCDEF"u8;
    private static ReadOnlySpan<byte> DigitPairs =>
        "00010203040506070809101112131415161718192021222324252627282930313233343536373839404142434445464748495051525354555657585960616263646566676869707172737475767778798081828384858687888990919293949596979899"u8;

    private byte[] _buf = new byte[InitialCapacity];
    private int _pos;

    public int Length => _pos;
    public ReadOnlySpan<byte> WrittenSpan => _buf.AsSpan(0, _pos);

    public void Reset()
    {
        _pos = 0;
        if (_buf.Length > MaxRetainedCapacity)
            _buf = new byte[InitialCapacity];
    }

    public void Rollback(int pos) => _pos = pos;

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private void Ensure(int extra)
    {
        if (_pos + extra > _buf.Length)
            Grow(extra);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private void Grow(int extra)
    {
        int next = Math.Max(_buf.Length * 2, _pos + extra);
        Array.Resize(ref _buf, next);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public void WriteBom()
    {
        Ensure(3);
        _buf[_pos++] = 0xEF;
        _buf[_pos++] = 0xBB;
        _buf[_pos++] = 0xBF;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public void WriteByte(byte b)
    {
        Ensure(1);
        _buf[_pos++] = b;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public void Write(ReadOnlySpan<byte> bytes)
    {
        Ensure(bytes.Length);
        bytes.CopyTo(_buf.AsSpan(_pos));
        _pos += bytes.Length;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public void WriteNewLine() => Write(NewLineBytes);

    public void WriteString(string s)
    {
        if (string.IsNullOrEmpty(s))
            return;

        Ensure(Encoding.UTF8.GetMaxByteCount(s.Length));
        _pos += Encoding.UTF8.GetBytes(s, _buf.AsSpan(_pos));
    }

    public void WriteHexBytes(List<byte> bytes)
    {
        Ensure(bytes.Count * 2);
        var hex = HexDigits;
        int p = _pos;
        for (int i = 0; i < bytes.Count; i++)
        {
            byte b = bytes[i];
            _buf[p++] = hex[b >> 4];
            _buf[p++] = hex[b & 0xF];
        }
        _pos = p;
    }

    public void WriteHexSpan(ReadOnlySpan<byte> bytes)
    {
        Ensure(bytes.Length * 2);
        var hex = HexDigits;
        int p = _pos;
        for (int i = 0; i < bytes.Length; i++)
        {
            byte b = bytes[i];
            _buf[p++] = hex[b >> 4];
            _buf[p++] = hex[b & 0xF];
        }
        _pos = p;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public void WriteCsvEscapedInnerUtf8(ReadOnlySpan<byte> utf8)
    {
        int idx = utf8.IndexOf((byte)'"');
        if (idx < 0)
        {
            Write(utf8);
            return;
        }

        int start = 0;
        while (start < utf8.Length)
        {
            idx = utf8[start..].IndexOf((byte)'"');
            if (idx < 0)
            {
                Write(utf8[start..]);
                break;
            }
            if (idx > 0)
                Write(utf8.Slice(start, idx));
            Write("\"\""u8);
            start += idx + 1;
        }
    }

    public void WriteQuotedCsvUtf8(ReadOnlySpan<byte> utf8)
    {
        WriteByte((byte)'"');
        WriteCsvEscapedInnerUtf8(utf8);
        WriteByte((byte)'"');
    }

    public void WriteQuotedCsvString(string value)
    {
        WriteByte((byte)'"');
        if (!string.IsNullOrEmpty(value))
        {
            int start = 0;
            while (start < value.Length)
            {
                int quoteIdx = value.IndexOf('"', start);
                if (quoteIdx < 0)
                {
                    WriteSpanChars(value.AsSpan(start));
                    break;
                }
                if (quoteIdx > start)
                    WriteSpanChars(value.AsSpan(start, quoteIdx - start));
                Write("\"\""u8);
                start = quoteIdx + 1;
            }
        }
        WriteByte((byte)'"');
    }

    public void WriteCsvEscapedString(string value)
    {
        if (string.IsNullOrEmpty(value))
            return;

        if (value.AsSpan().IndexOfAny(CsvEscapeChars) < 0)
        {
            WriteString(value);
            return;
        }
        WriteQuotedCsvString(value);
    }

    private void WriteSpanChars(ReadOnlySpan<char> chars)
    {
        Ensure(Encoding.UTF8.GetMaxByteCount(chars.Length));
        _pos += Encoding.UTF8.GetBytes(chars, _buf.AsSpan(_pos));
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public void WriteUInt8(byte value)
    {
        Ensure(3);
        int p = _pos;
        var buf = _buf;
        if (value < 10)
        {
            buf[p++] = (byte)('0' + value);
        }
        else if (value < 100)
        {
            var pairs = DigitPairs;
            int idx = value * 2;
            buf[p++] = pairs[idx];
            buf[p++] = pairs[idx + 1];
        }
        else
        {
            int q = value / 100;
            int r = (value - q * 100) * 2;
            var pairs = DigitPairs;
            buf[p++] = (byte)('0' + q);
            buf[p++] = pairs[r];
            buf[p++] = pairs[r + 1];
        }
        _pos = p;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public void WriteInt8(sbyte value)
    {
        if (value >= 0)
        {
            WriteUInt8((byte)value);
            return;
        }
        Ensure(4);
        _buf[_pos++] = (byte)'-';
        WriteUInt8((byte)(-value));
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public void WriteUInt32(uint value)
    {
        if (value < 10)
        {
            Ensure(1);
            _buf[_pos++] = (byte)('0' + value);
            return;
        }
        if (value < 100)
        {
            Ensure(2);
            var pairs = DigitPairs;
            int idx = (int)value * 2;
            _buf[_pos++] = pairs[idx];
            _buf[_pos++] = pairs[idx + 1];
            return;
        }
        WriteUInt32Slow(value);
    }

    private void WriteUInt32Slow(uint value)
    {
        Ensure(10);
        Span<byte> tmp = stackalloc byte[10];
        int i = 10;
        var pairs = DigitPairs;
        while (value >= 100)
        {
            uint q = value / 100;
            int r = (int)(value - q * 100) * 2;
            tmp[--i] = pairs[r + 1];
            tmp[--i] = pairs[r];
            value = q;
        }
        if (value >= 10)
        {
            int r = (int)value * 2;
            tmp[--i] = pairs[r + 1];
            tmp[--i] = pairs[r];
        }
        else
        {
            tmp[--i] = (byte)('0' + value);
        }
        int len = 10 - i;
        tmp.Slice(i, len).CopyTo(_buf.AsSpan(_pos));
        _pos += len;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public void WriteInt32(int value)
    {
        if (value >= 0)
        {
            WriteUInt32((uint)value);
            return;
        }
        Ensure(11);
        _buf[_pos++] = (byte)'-';
        WriteUInt32(unchecked((uint)(-value)));
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public void WriteFormattable<T>(T val)
        where T : IUtf8SpanFormattable
    {
        Ensure(64);
        if (val.TryFormat(_buf.AsSpan(_pos), out int written, default, CultureInfo.InvariantCulture))
        {
            _pos += written;
            return;
        }
        throw new InvalidOperationException("UTF-8 formatting failed");
    }

    public void WriteColumnType(ExcelColumnDataType type)
    {
        switch (type)
        {
            case ExcelColumnDataType.String:
                Write("String"u8);
                break;
            case ExcelColumnDataType.Bool:
                Write("Bool"u8);
                break;
            case ExcelColumnDataType.Int8:
                Write("Int8"u8);
                break;
            case ExcelColumnDataType.UInt8:
                Write("UInt8"u8);
                break;
            case ExcelColumnDataType.Int16:
                Write("Int16"u8);
                break;
            case ExcelColumnDataType.UInt16:
                Write("UInt16"u8);
                break;
            case ExcelColumnDataType.Int32:
                Write("Int32"u8);
                break;
            case ExcelColumnDataType.UInt32:
                Write("UInt32"u8);
                break;
            case ExcelColumnDataType.Float32:
                Write("Float32"u8);
                break;
            case ExcelColumnDataType.Int64:
                Write("Int64"u8);
                break;
            case ExcelColumnDataType.UInt64:
                Write("UInt64"u8);
                break;
            case ExcelColumnDataType.PackedBool0:
                Write("PackedBool0"u8);
                break;
            case ExcelColumnDataType.PackedBool1:
                Write("PackedBool1"u8);
                break;
            case ExcelColumnDataType.PackedBool2:
                Write("PackedBool2"u8);
                break;
            case ExcelColumnDataType.PackedBool3:
                Write("PackedBool3"u8);
                break;
            case ExcelColumnDataType.PackedBool4:
                Write("PackedBool4"u8);
                break;
            case ExcelColumnDataType.PackedBool5:
                Write("PackedBool5"u8);
                break;
            case ExcelColumnDataType.PackedBool6:
                Write("PackedBool6"u8);
                break;
            case ExcelColumnDataType.PackedBool7:
                Write("PackedBool7"u8);
                break;
            default:
                WriteString(type.ToString());
                break;
        }
    }
}
