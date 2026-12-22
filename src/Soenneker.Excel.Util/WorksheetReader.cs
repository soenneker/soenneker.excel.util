using System;
using System.Buffers;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Threading;
using System.Xml;

namespace Soenneker.Excel.Util;

internal sealed class WorksheetReader<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T> : IDisposable where T : new()
{
    private static readonly Uri WorkbookUri = new("file:///xl/workbook.xml");
    private static readonly XmlReaderSettings ReaderSettings = new() { CloseInput = true, DtdProcessing = DtdProcessing.Prohibit };

    private readonly CancellationToken _token;
    private readonly ZipArchiveEntry _sheet;
    private readonly bool _date1904;
    private readonly List<string> _strings = [];
    private char[]? _buffer;
    private ExcelColumn<T>?[] _map = [];
    private bool _header = true;
    private CompactSheet? _compact;
    private XmlReader? _xml;

    private readonly ExcelCellFormats? _formats;

    internal WorksheetReader(ZipArchive zip, string? name, CancellationToken token, bool readStyles = false)
    {
        _token = token;
        using XmlReader workbook = Open(Required(zip, "xl/workbook.xml"));
        string? id = null;
        while (workbook.Read())
        {
            if (workbook.NodeType != XmlNodeType.Element)
                continue;
            if (workbook.LocalName == "workbookPr")
                _date1904 = workbook.GetAttribute("date1904") is "1" or "true";
            if (workbook.LocalName == "sheet" && (name == null || string.Equals(workbook.GetAttribute("name"), name, StringComparison.Ordinal)))
            {
                while (workbook.MoveToNextAttribute())
                    if (workbook.LocalName == "id")
                        id = workbook.Value;
                break;
            }
        }
        if (id == null)
            throw new ArgumentException($"Worksheet '{name}' was not found.", nameof(name));

        using XmlReader relationships = Open(Required(zip, "xl/_rels/workbook.xml.rels"));
        ZipArchiveEntry? sheet = null;
        while (relationships.Read())
        {
            if (relationships.NodeType != XmlNodeType.Element || relationships.LocalName != "Relationship" ||
                relationships.GetAttribute("TargetMode") == "External")
                continue;

            string? type = relationships.GetAttribute("Type");
            bool shared = type?.EndsWith("/sharedStrings", StringComparison.Ordinal) == true;
            bool styles = readStyles && type?.EndsWith("/styles", StringComparison.Ordinal) == true;
            if (!shared && !styles && relationships.GetAttribute("Id") != id)
                continue;

            string target = relationships.GetAttribute("Target") ?? throw new InvalidDataException("Missing relationship target.");
            var part = new Uri(WorkbookUri, target);
            ZipArchiveEntry entry = Required(zip, Uri.UnescapeDataString(part.AbsolutePath.TrimStart('/')));
            if (styles)
            {
                using XmlReader xml = Open(entry);
                _formats = new ExcelCellFormats();
                _formats.Load(xml);
            }
            else if (shared)
            {
                using XmlReader strings = Open(entry);
                if (strings.MoveToContent() == XmlNodeType.Element && int.TryParse(strings.GetAttribute("uniqueCount"), out int count)
                    && count > 0 && count <= Math.Min(entry.Length / 5, 262144))
                    _strings.Capacity = count;
                while (strings.Read())
                {
                    if (strings.NodeType != XmlNodeType.Element || strings.LocalName != "si")
                        continue;
                    token.ThrowIfCancellationRequested();
                    _strings.Add(ReadText(strings));
                }
            }
            else
                sheet = entry;
        }

        _sheet = sheet ?? throw new InvalidDataException("Missing worksheet relationship.");
    }

    private static ZipArchiveEntry Required(ZipArchive zip, string path) =>
        zip.GetEntry(path) ?? throw new InvalidDataException($"Missing workbook part: {path}");

    private static XmlReader Open(ZipArchiveEntry entry) =>
        XmlReader.Create(entry.Open(), ReaderSettings);

    public void Dispose()
    {
        _compact?.Dispose();
        _xml?.Dispose();
    }

    internal IEnumerable<ExcelTextRow> ReadTextRows()
    {
        using XmlReader xml = Open(_sheet);
        int number = 0;
        while (xml.Read())
        {
            if (xml.NodeType != XmlNodeType.Element || xml.LocalName != "row")
                continue;

            _token.ThrowIfCancellationRequested();
            int next = xml.GetAttribute("r") is { } reference ? XmlConvert.ToInt32(reference) : number + 1;
            if (next <= number || next > 1048576)
                throw new InvalidDataException("Invalid worksheet row number.");
            number = next;
            if (xml.IsEmptyElement)
                continue;

            var cells = new Dictionary<int, string>();
            bool formula = false;
            int index = -1;
            int depth = xml.Depth;
            while (xml.Read() && xml.Depth > depth)
            {
                if (xml.NodeType != XmlNodeType.Element || xml.LocalName != "c")
                    continue;

                int style = xml.GetAttribute("s") is { } s ? XmlConvert.ToInt32(s) : 0;
                index = Attributes(xml, index + 1, out char type);
                if (xml.IsEmptyElement)
                    continue;

                string? value = null;
                int cellDepth = xml.Depth;
                while (xml.Read() && xml.Depth > cellDepth)
                {
                    if (xml.NodeType != XmlNodeType.Element)
                        continue;
                    if (xml.LocalName == "f")
                        formula = true;
                    else if (xml.LocalName == "is")
                        value = ReadText(xml);
                    else if (xml.LocalName == "v" && !xml.IsEmptyElement)
                    {
                        string raw = xml.ReadString();
                        value = type switch
                        {
                            's' => Shared(raw),
                            'b' => raw is "1" or "true" ? bool.TrueString : bool.FalseString,
                            'n' => _formats?.Format(raw, style, _date1904) ?? raw,
                            'd' when DateTimeOffset.TryParse(raw, CultureInfo.InvariantCulture, DateTimeStyles.None, out var date)
                                => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
                            _ => ExcelText.Decode(raw)
                        };
                    }
                }
                if (value != null)
                    cells[index + 1] = value;
            }

            if (formula || cells.Count > 0)
                yield return new ExcelTextRow(number, cells, formula);
        }
    }

    internal List<T> ReadAll()
    {
        var rows = new List<T>();
        while (TryRead(out T item, rows))
            rows.Add(item);
        return rows;
    }

    private void Reserve(List<T>? rows, int count)
    {
        if (rows != null && count > 1 && count <= Math.Min(_sheet.Length / 12, 131072))
            rows.EnsureCapacity(count - 1);
    }

    internal bool TryRead(out T item, List<T>? rows = null)
    {
        if (_xml == null)
        {
            if (_compact == null)
            {
                _compact = new CompactSheet(_sheet);
                if (_compact.Start())
                    Reserve(rows, _compact.RowHint);
                else
                    ResumeXml();
            }
            if (_compact != null)
            {
                if (TryCompact(_compact, out item, out bool done))
                    return !done;
                ResumeXml();
            }
        }
        return TryXml(_xml!, out item, rows);
    }

    private void ResumeXml()
    {
        // Replay only XML tokens. Previously yielded rows and their setters must never run twice.
        int skip = _compact!.RowsRead;
        _compact.Dispose();
        _compact = null;
        _xml = Open(_sheet);
        while (skip > 0 && _xml.Read())
        {
            if (_xml.NodeType == XmlNodeType.EndElement && _xml.LocalName == "row")
            {
                _token.ThrowIfCancellationRequested();
                skip--;
            }
        }
    }

    private bool TryCompact(CompactSheet sheet, out T item, out bool done)
    {
        // Keep scratch space bounded. Wider or more complex rows use the XML path.
        Span<CompactCell> cells = stackalloc CompactCell[128];
        item = default!;
        done = false;
        while (sheet.TryRow(cells, out ReadOnlySpan<char> row, out int count))
        {
            _token.ThrowIfCancellationRequested();
            if (row.IsEmpty)
            {
                done = true;
                return true;
            }
            bool used = false;
            foreach (ref readonly CompactCell cell in cells[..count])
            {
                if (cell.Length == 0)
                    continue;
                ExcelColumn<T>? column = cell.Column < _map.Length ? _map[cell.Column] : null;
                if (!_header && column == null && used)
                    continue;
                ReadOnlySpan<char> value = row.Slice(cell.Offset, cell.Length);
                string? text = cell.Type switch
                {
                    's' => Shared(value),
                    'b' => value is "1" or "true" ? bool.TrueString : bool.FalseString,
                    _ => null
                };
                if (text != null)
                    value = text;
                Assign(ref item, ref used, column, cell.Column, value, text, cell.Type == 'n');
            }

            if (!used)
                continue;
            if (!_header)
                return true;
            _header = false;
        }
        return false;
    }

    private bool TryXml(XmlReader xml, out T item, List<T>? rows)
    {
        item = default!;
        while (xml.Read())
        {
            if (xml.NodeType != XmlNodeType.Element)
                continue;
            if (_header && rows != null && xml.LocalName == "dimension" && xml.GetAttribute("ref") is { } range)
            {
                Reserve(rows, CompactSheet.LastRow(range));
            }
            if (xml.LocalName != "row" || xml.IsEmptyElement)
                continue;

            _token.ThrowIfCancellationRequested();
            int index = -1;
            bool used = false;
            int depth = xml.Depth;
            while (xml.Read() && xml.Depth > depth)
            {
                if (xml.NodeType != XmlNodeType.Element || xml.LocalName != "c")
                    continue;

                index = Attributes(xml, index + 1, out char type);
                if (xml.IsEmptyElement)
                    continue;
                ExcelColumn<T>? column = index < _map.Length ? _map[index] : null;
                if (!_header && column == null && used)
                    continue;

                ReadOnlySpan<char> value = ReadCell(xml, type, out string? text, out bool numeric);
                Assign(ref item, ref used, column, index, value, text, numeric);
            }

            if (!used)
                continue;
            if (!_header)
                return true;
            _header = false;
        }
        return false;
    }

    private void Assign(ref T item, ref bool used, ExcelColumn<T>? column, int index, ReadOnlySpan<char> value, string? text, bool numeric)
    {
        if (value.IsEmpty)
            return;
        if (!_header && !used)
            item = new T();
        used = true;
        if (_header)
            Map(index, text ?? value.ToString());
        else if (column != null && (column.Scalar == typeof(string) || !value.IsWhiteSpace()))
        {
            if (numeric && column.SetSerial is { } setDate)
                setDate(ref item, double.Parse(value, CultureInfo.InvariantCulture), _date1904);
            else
                column.Set(ref item, value, text);
        }
    }

    private string Shared(ReadOnlySpan<char> value)
    {
        int index = int.Parse(value, CultureInfo.InvariantCulture);
        if ((uint)index >= (uint)_strings.Count)
            throw new InvalidDataException("Invalid shared string index.");
        return _strings[index];
    }

    private void Map(int index, string header)
    {
        foreach (ExcelColumn<T> column in ExcelColumn<T>.Columns)
        {
            if (column.Name != header || Array.IndexOf(_map, column) >= 0)
                continue;
            if (index >= _map.Length)
                Array.Resize(ref _map, Math.Max(index + 1, Math.Max(8, _map.Length * 2)));
            _map[index] = column;
            break;
        }
    }

    // Read the short attributes into the same scratch space as the cell value.
    // XmlReader.Value would allocate a reference and a type string per cell.
    private int Attributes(XmlReader xml, int index, out char type)
    {
        char[] buffer = _buffer ??= new char[128];
        type = 'n';
        while (xml.MoveToNextAttribute())
        {
            if (xml.LocalName == "r")
            {
                int count = xml.ReadValueChunk(buffer, 0, 12);
                int column = 0;
                for (int i = 0; i < count && char.IsAsciiLetter(buffer[i]); i++)
                {
                    column = column * 26 + char.ToUpperInvariant(buffer[i]) - 'A' + 1;
                    if (column > 16384)
                        throw new InvalidDataException("Cell outside worksheet bounds.");
                }
                index = column - 1;
            }
            else if (xml.LocalName == "t")
                type = xml.ReadValueChunk(buffer, 0, 10) == 1 ? buffer[0] : 't';
        }
        xml.MoveToElement();
        if ((uint)index >= 16384)
            throw new InvalidDataException("Invalid cell reference.");
        return index;
    }

    private ReadOnlySpan<char> ReadCell(XmlReader xml, char type, out string? text, out bool numeric)
    {
        char[] buffer = _buffer ??= new char[128];
        text = null;
        numeric = type == 'n';
        int depth = xml.Depth;
        while (xml.Read() && xml.Depth > depth)
        {
            if (xml.NodeType != XmlNodeType.Element || xml.IsEmptyElement)
                continue;
            if (xml.LocalName == "is")
                return text = ReadText(xml);
            if (xml.LocalName != "v")
                continue;

            if (type is 't' or 'd' or 'e')
                return text = ExcelText.Decode(xml.ReadString());
            if (!xml.Read() || xml.NodeType is not (XmlNodeType.Text or XmlNodeType.CDATA))
                return default;

            int length = xml.ReadValueChunk(buffer, 0, buffer.Length);
            ReadOnlySpan<char> value = buffer.AsSpan(0, length);
            if (length == buffer.Length)
                throw new InvalidDataException("Excessively long numeric cell.");
            if (type == 's')
                return text = Shared(value);
            if (type == 'b')
                return text = value is "1" or "true" ? bool.TrueString : bool.FalseString;
            return value;
        }
        return default;
    }

    private static string ReadText(XmlReader xml)
    {
        if (xml.IsEmptyElement)
            return string.Empty;
        int depth = xml.Depth;
        string? first = null;
        string? second = null;
        string[]? runs = null;
        int count = 0;
        try
        {
            while (xml.Read() && xml.Depth > depth)
            {
                if (xml.NodeType != XmlNodeType.Element)
                    continue;
                if (xml.LocalName == "rPh" && !xml.IsEmptyElement)
                {
                    int phoneticDepth = xml.Depth;
                    while (xml.Read() && xml.Depth > phoneticDepth) { }
                }
                else if (xml.LocalName == "t")
                {
                    string run = ExcelText.Decode(xml.ReadString());
                    if (first == null)
                        first = run;
                    else if (second == null)
                        second = run;
                    else
                    {
                        if (runs == null)
                        {
                            runs = ArrayPool<string>.Shared.Rent(8);
                            runs[count++] = first;
                            runs[count++] = second;
                        }
                        else if (count == runs.Length)
                        {
                            string[] larger = ArrayPool<string>.Shared.Rent(count * 2);
                            runs.CopyTo(larger, 0);
                            ArrayPool<string>.Shared.Return(runs, clearArray: true);
                            runs = larger;
                        }
                        runs[count++] = run;
                    }
                }
            }

            if (runs != null)
                return string.Concat(runs.AsSpan(0, count));
            return second == null ? first ?? string.Empty : string.Concat(first, second);
        }
        finally
        {
            if (runs != null)
                ArrayPool<string>.Shared.Return(runs, clearArray: true);
        }
    }
}
