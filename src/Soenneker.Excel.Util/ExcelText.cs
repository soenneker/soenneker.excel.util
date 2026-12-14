using System;
using System.Buffers;
using System.Globalization;
using System.IO;

namespace Soenneker.Excel.Util;

internal static class ExcelText
{
    private static readonly SearchValues<char> Special = SearchValues.Create(
        "&<>_\0\u0001\u0002\u0003\u0004\u0005\u0006\u0007\b\u000b\f\r\u000e\u000f\u0010\u0011\u0012\u0013\u0014\u0015\u0016\u0017\u0018\u0019\u001a\u001b\u001c\u001d\u001e\u001f\ufffe\uffff");

    internal static void Write(StreamWriter writer, ReadOnlySpan<char> value)
    {
        bool runs = FindEscape(value) >= 0;
        if (runs)
            writer.Write(" t=\"inlineStr\"><is><r><t xml:space=\"preserve\">");
        else if (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[^1]))
            writer.Write(" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
        else
            writer.Write(" t=\"inlineStr\"><is><t>");

        int index;
        while ((index = value.IndexOfAny(Special)) >= 0)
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
                default: writer.Write($"_x{(int)value[0]:X4}_"); break;
            }
            value = value[1..];
        }
        writer.Write(value);
        writer.Write(runs ? "</t></r></is></c>" : "</t></is></c>");
    }

    internal static string Decode(string value)
    {
        int first = FindEscape(value);
        if (first < 0)
            return value;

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
        int first = FindEscape(value);
        return first < 0 ? value.Length : Decode(value, value, first);
    }

    private static int Decode(ReadOnlySpan<char> source, Span<char> destination, int first)
    {
        int written = 0;
        int index = first;
        while (index >= 0)
        {
            source[..index].CopyTo(destination[written..]);
            written += index;
            destination[written++] = (char)ushort.Parse(source.Slice(index + 2, 4), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            source = source[(index + 7)..];
            index = FindEscape(source);
        }

        source.CopyTo(destination[written..]);
        return written + source.Length;
    }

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
