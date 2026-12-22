using System;
using System.Buffers;
using System.Globalization;
using System.IO;
using System.Runtime.CompilerServices;

namespace Soenneker.Excel.Util;

internal static class ExcelText
{
    private static readonly SearchValues<char> Special = SearchValues.Create(
        "&<>_\0\u0001\u0002\u0003\u0004\u0005\u0006\u0007\b\u000b\f\r\u000e\u000f\u0010\u0011\u0012\u0013\u0014\u0015\u0016\u0017\u0018\u0019\u001a\u001b\u001c\u001d\u001e\u001f\ufffe\uffff");

    internal static void Write(StreamWriter writer, ReadOnlySpan<char> value)
    {
        int index = value.IndexOfAny(Special);
        bool runs = index >= 0 && FindEscape(value[index..]) >= 0;
        if (runs)
            writer.Write(" t=\"inlineStr\"><is><r><t xml:space=\"preserve\">");
        else if (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[^1]))
            writer.Write(" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
        else
            writer.Write(" t=\"inlineStr\"><is><t>");

        while (index >= 0)
        {
            writer.Write(value[..index]);
            value = value[index..];
            switch (value[0])
            {
                case '&': writer.Write("&amp;"); break;
                case '<': writer.Write("&lt;"); break;
                case '>': writer.Write("&gt;"); break;
                case '_':
                    writer.Write('_');
                    // Keep literal escape-like text in separate runs. Some readers
                    // expose the encoded underscore in inline strings verbatim.
                    if (IsEscape(value))
                        writer.Write("</t></r><r><t xml:space=\"preserve\">");
                    break;
                case '\r': writer.Write("&#13;"); break;
                default: WriteEscape(writer, value[0]); break;
            }
            value = value[1..];
            index = value.IndexOfAny(Special);
        }
        writer.Write(value);
        writer.Write(runs ? "</t></r></is></c>" : "</t></is></c>");
    }

    private static void WriteEscape(StreamWriter writer, char value)
    {
        Span<char> escape = stackalloc char[7];
        escape[0] = '_';
        escape[1] = 'x';
        ((int)value).TryFormat(escape[2..6], out _, "X4", CultureInfo.InvariantCulture);
        escape[6] = '_';
        writer.Write(escape);
    }

    internal static string Decode(string value)
    {
        if (value.Length < 7)
            return value;

        int first = FindEscape(value);
        return first < 0 ? value : DecodeEscaped(value, first);
    }

    private static string DecodeEscaped(string value, int first)
    {
        if (value.Length <= 256)
        {
            Span<char> buffer = stackalloc char[value.Length];
            int written = Decode(value, buffer, first);
            return new string(buffer[..written]);
        }

        int size = value.Length;
        for (int index = first; index >= 0;)
        {
            size -= 6;
            int next = FindEscape(value.AsSpan(index + 7));
            index = next < 0 ? -1 : index + 7 + next;
        }

        return string.Create(size, (value, first), static (destination, state) =>
            Decode(state.value, destination, state.first));
    }

    internal static int DecodeInPlace(Span<char> value)
    {
        if (value.Length < 7)
            return value.Length;

        int first = FindEscape(value);
        return first < 0 ? value.Length : Decode(value, value, first);
    }

    [MethodImpl(MethodImplOptions.AggressiveOptimization)]
    private static int Decode(ReadOnlySpan<char> source, Span<char> destination, int first)
    {
        int written = 0;
        int index = first;
        while (index >= 0)
        {
            source[..index].CopyTo(destination[written..]);
            written += index;
            // FindEscape already checked all four digits.
            ReadOnlySpan<char> hex = source.Slice(index + 2, 4);
            destination[written++] = (char)((Hex(hex[0]) << 12) | (Hex(hex[1]) << 8) | (Hex(hex[2]) << 4) | Hex(hex[3]));
            source = source[(index + 7)..];
            index = FindEscape(source);
        }

        source.CopyTo(destination[written..]);
        return written + source.Length;
    }

    private static int Hex(char digit) => digit <= '9' ? digit - '0' : (digit | 32) - 'a' + 10;

    private static int FindEscape(ReadOnlySpan<char> value)
    {
        int offset = 0;
        while (offset <= value.Length - 7)
        {
            int index = value[offset..].IndexOf("_x");
            if (index < 0)
                break;
            offset += index;
            if (IsEscape(value[offset..]))
                return offset;
            offset += 2;
        }

        return -1;
    }

    private static bool IsEscape(ReadOnlySpan<char> text) =>
        text.Length >= 7 && text[0] == '_' && text[1] == 'x' && text[6] == '_' &&
        char.IsAsciiHexDigit(text[2]) && char.IsAsciiHexDigit(text[3]) && char.IsAsciiHexDigit(text[4]) && char.IsAsciiHexDigit(text[5]);
}
