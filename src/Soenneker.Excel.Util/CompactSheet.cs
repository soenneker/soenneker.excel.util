using System;
using System.Buffers;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace Soenneker.Excel.Util;

// Fast path for compact, rectangular Open XML. A row is fully recognized before
// any user setters run. Other layouts resume through XmlReader at the same row.
internal sealed class CompactSheet : IDisposable
{
    private static readonly SearchValues<char> Invalid = SearchValues.Create(
        "\0\u0001\u0002\u0003\u0004\u0005\u0006\u0007\b\u000b\f\u000e\u000f\u0010\u0011\u0012\u0013\u0014\u0015\u0016\u0017\u0018\u0019\u001a\u001b\u001c\u001d\u001e\u001f\ufffe\uffff");
    private static readonly UTF8Encoding Utf8 = new(true, true);
    private readonly StreamReader _reader;
    private readonly char[] _buffer;
    private int _start;
    private int _end;
    private bool _prefixed;

    internal int RowsRead { get; private set; }
    internal int RowHint { get; private set; }

    internal CompactSheet(ZipArchiveEntry entry)
    {
        _reader = new StreamReader(entry.Open(), Utf8, detectEncodingFromByteOrderMarks: true, bufferSize: 2048);
        _buffer = ArrayPool<char>.Shared.Rent(32768);
    }

    public void Dispose()
    {
        _reader.Dispose();
        ArrayPool<char>.Shared.Return(_buffer);
    }

    internal bool Start()
    {
        Fill();
        ReadOnlySpan<char> data = _buffer.AsSpan(0, _end);
        if (data.StartsWith("<?xml "))
        {
            int declaration = data.IndexOf("?>");
            if (declaration < 0)
                return false;
            var attributes = data[..declaration];
            if (attributes.Contains("encoding", StringComparison.Ordinal) &&
                !attributes.Contains("utf-8", StringComparison.OrdinalIgnoreCase))
                return false;
            data = data[(declaration + 2)..];
        }

        _prefixed = data.StartsWith("<x:worksheet ");
        if (!_prefixed && !data.StartsWith("<worksheet "))
            return false;

        ReadOnlySpan<char> tag = _prefixed ? "<x:sheetData>" : "<sheetData>";
        int pos = data.IndexOf(tag);
        if (pos < 0 || data[..pos].IndexOf("<!") >= 0 || data[..pos].IndexOf("<?") >= 0)
            return false;
        _start = _end - data.Length + pos + tag.Length;
        const string dimensionTag = "dimension ref=\"";
        int dimension = data[..pos].IndexOf(dimensionTag);
        if (dimension >= 0)
        {
            ReadOnlySpan<char> range = data[(dimension + dimensionTag.Length)..pos];
            int quote = range.IndexOf('"');
            if (quote > 0)
                RowHint = LastRow(range[..quote]);
        }
        return true;
    }

    internal static int LastRow(ReadOnlySpan<char> range)
    {
        int start = range.Length;
        while (start > 0 && char.IsAsciiDigit(range[start - 1]))
            start--;
        return int.TryParse(range[start..], NumberStyles.None, CultureInfo.InvariantCulture, out int count) ? count : 0;
    }

    private void Fill()
    {
        int remaining = _end - _start;
        if (remaining > 0)
            _buffer.AsSpan(_start, remaining).CopyTo(_buffer);
        _start = 0;
        _end = remaining + _reader.ReadBlock(_buffer, remaining, _buffer.Length - remaining);
        if (_buffer.AsSpan(remaining, _end - remaining).ContainsAny(Invalid))
            throw new InvalidDataException("Invalid XML character in worksheet.");
    }

    internal bool TryRow(scoped Span<CompactCell> cells, out ReadOnlySpan<char> row, out int count)
    {
        count = 0;
        row = default;
        // Refill only when the next complete row isn't already in the window.
        ReadOnlySpan<char> close = _prefixed ? "</x:row>" : "</row>";
        Span<char> data = _buffer.AsSpan(_start, _end - _start);
        int end = data.IndexOf(close);
        if (end < 0 && _start != 0)
        {
            Fill();
            data = _buffer.AsSpan(0, _end);
            end = data.IndexOf(close);
        }
        if (end < 0)
        {
            return data.StartsWith(_prefixed ? "</x:sheetData>" : "</sheetData>") &&
                   data.TrimEnd().EndsWith(_prefixed ? "</x:worksheet>" : "</worksheet>") && _reader.Peek() < 0;
        }
        data = data[..end];
        ReadOnlySpan<char> open = _prefixed ? "<x:row" : "<row";
        if (!data.StartsWith(open) || data.Length <= open.Length || data[open.Length] is not (' ' or '>'))
            return false;
        int cursor = data.IndexOf('>') + 1;
        if (cursor < 2 || data[cursor - 2] == '/' || data[1..cursor].Contains('<'))
            return false;

        int column = -1;
        while (cursor < data.Length)
        {
            if (count == cells.Length || !Cell(data, ref cursor, ref column, out cells[count]))
                return false;
            count++;
        }

        row = data;
        _start += end + close.Length;
        RowsRead++;
        return true;
    }

    private bool Cell(Span<char> row, ref int cursor, ref int column, out CompactCell cell)
    {
        cell = default;
        ReadOnlySpan<char> open = _prefixed ? "<x:c" : "<c";
        if (!row[cursor..].StartsWith(open))
            return false;
        cursor += open.Length;
        column++;
        char type = 'n';
        while (cursor < row.Length && row[cursor] == ' ')
        {
            cursor++;
            if (cursor + 3 >= row.Length || row[cursor + 1] != '=' || row[cursor + 2] != '"')
                return false;
            char key = row[cursor];
            cursor += 3;
            int length = row[cursor..].IndexOf('"');
            if (length <= 0)
                return false;
            ReadOnlySpan<char> value = row.Slice(cursor, length);
            cursor += length + 1;
            switch (key)
            {
                case 'r':
                    int i = 0;
                    int number = 0;
                    while (i < value.Length && value[i] is >= 'A' and <= 'Z')
                    {
                        number = number * 26 + value[i++] - 'A' + 1;
                        if (number > 16384)
                            return false;
                    }
                    if (number == 0 || i == value.Length || value[i..].ContainsAnyExceptInRange('0', '9'))
                        return false;
                    column = number - 1;
                    break;
                case 's':
                    if (value.ContainsAnyExceptInRange('0', '9'))
                        return false;
                    break;
                case 't':
                    type = value switch { "s" => 's', "n" => 'n', "b" => 'b', "inlineStr" => 'i', _ => '?' };
                    if (type == '?')
                        return false;
                    break;
                default:
                    return false;
            }
        }

        if (row[cursor..].StartsWith("/>"))
        {
            cursor += 2;
            return true;
        }
        ReadOnlySpan<char> start = _prefixed ? "><x:v>" : "><v>";
        ReadOnlySpan<char> stop = _prefixed ? "</x:v></x:c>" : "</v></c>";
        if (type == 'i')
        {
            start = _prefixed ? "><x:is><x:t>" : "><is><t>";
            stop = _prefixed ? "</x:t></x:is></x:c>" : "</t></is></c>";
            if (!row[cursor..].StartsWith(start))
                start = _prefixed ? "><x:is><x:t xml:space=\"preserve\">" : "><is><t xml:space=\"preserve\">";
        }
        if (!row[cursor..].StartsWith(start))
            return false;
        cursor += start.Length;
        int size = row[cursor..].IndexOf('<');
        if (size < 0 || !row[(cursor + size)..].StartsWith(stop))
            return false;
        int offset = cursor;
        cursor += size + stop.Length;
        Span<char> content = row.Slice(offset, size);
        if (type == 'i')
        {
            if (content.Contains('\r'))
                return false;
            size = Unescape(content);
            if (size < 0)
                return false;

            size = ExcelText.DecodeInPlace(content[..size]);
        }
        else if (content.Contains('&') || size >= 128)
            return false;
        cell = new CompactCell(column, type, offset, size);
        return true;
    }

    // The buffer is private to this reader. Decode the five XML entities in place.
    private static int Unescape(Span<char> text)
    {
        int pos = text.IndexOf('&');
        if (pos < 0)
            return text.Length;
        int written = pos;
        while (pos < text.Length)
        {
            if (text[pos] != '&')
                text[written++] = text[pos++];
            else
            {
                ReadOnlySpan<char> entity = text[pos..];
                if (entity.StartsWith("&amp;")) { text[written++] = '&'; pos += 5; }
                else if (entity.StartsWith("&lt;")) { text[written++] = '<'; pos += 4; }
                else if (entity.StartsWith("&gt;")) { text[written++] = '>'; pos += 4; }
                else if (entity.StartsWith("&quot;")) { text[written++] = '"'; pos += 6; }
                else if (entity.StartsWith("&apos;")) { text[written++] = '\''; pos += 6; }
                else if (entity.StartsWith("&#13;")) { text[written++] = '\r'; pos += 5; }
                else return -1;
            }
        }
        return written;
    }
}
