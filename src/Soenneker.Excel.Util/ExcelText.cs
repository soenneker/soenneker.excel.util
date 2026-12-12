using System;
using System.Buffers;
using System.Globalization;
using System.IO;
using System.Text;

namespace Soenneker.Excel.Util;

internal static class ExcelText
{
    private static readonly SearchValues<char> Special = SearchValues.Create(
        "&<>_\0\u0001\u0002\u0003\u0004\u0005\u0006\u0007\b\u000b\f\r\u000e\u000f\u0010\u0011\u0012\u0013\u0014\u0015\u0016\u0017\u0018\u0019\u001a\u001b\u001c\u001d\u001e\u001f\ufffe\uffff");

    internal static void Write(StreamWriter writer, ReadOnlySpan<char> value)
    {
        bool runs = value.IndexOf("_x") >= 0;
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
        int index = value.IndexOf("_x", StringComparison.Ordinal);
        if (index < 0)
            return value;

        var result = new StringBuilder(value.Length);
        result.Append(value, 0, index);
        for (int i = index; i < value.Length; i++)
        {
            if (IsEscape(value.AsSpan(i)))
            {
                result.Append((char)ushort.Parse(value.AsSpan(i + 2, 4), NumberStyles.HexNumber, CultureInfo.InvariantCulture));
                i += 6;
            }
            else
                result.Append(value[i]);
        }
        return result.ToString();
    }

    private static bool IsEscape(ReadOnlySpan<char> text) =>
        text.Length >= 7 && text[0] == '_' && text[1] == 'x' && text[6] == '_' &&
        char.IsAsciiHexDigit(text[2]) && char.IsAsciiHexDigit(text[3]) && char.IsAsciiHexDigit(text[4]) && char.IsAsciiHexDigit(text[5]);
}
