using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml;
using AwesomeAssertions;
using ClosedXML.Excel;
using Microsoft.Extensions.Logging.Abstractions;
using Soenneker.Excel.Util.Tests.Dtos;

namespace Soenneker.Excel.Util.Tests;

public class CompactSheetTests
{
    private readonly ExcelUtil _excel = new(NullLogger<ExcelUtil>.Instance);

    [Test]
    public void Falls_back_after_many_rows_without_repeating_or_losing_values()
    {
        using var stream = new MemoryStream();
        _excel.Write(Enumerable.Range(1, 3000).Select(i => new Person { Age = i, Name = $"A & B {i} 😀" }), stream);
        ReplaceSheet(stream, xml => xml.Replace("<v>2501</v>", "<f>2500+1</f><v>2501</v>"));

        var rows = _excel.ReadRows<Person>(stream).ToList();
        rows.Select(p => p.Age).Should().Equal(Enumerable.Range(1, 3000));
        rows[2500].Name.Should().Be("A & B 2501 😀");
    }

    [Test]
    public void Large_row_across_buffers_keeps_surrounding_rows()
    {
        using var stream = new MemoryStream();
        var large = new string('&', 30000);
        _excel.Write<Person>([new() { Age = 5 }, new() { Name = large }, new() { Age = 7 }], stream);
        stream.Position = 0;
        var people = _excel.ReadRows<Person>(stream).ToList();
        people.Should().HaveCount(3);
        people[0].Age.Should().Be(5);
        people[1].Name.Should().Be(large);
        people[2].Age.Should().Be(7);
    }

    [Test]
    public void Optional_compression_preserves_empty_columns_and_escaped_text()
    {
        using var stream = new MemoryStream();
        _excel.Write<Person>([new() { Email = " one & <two> _x0041_ " }, new() { Name = "ok", Email = "last" }],
            stream, CompressionLevel.Optimal);
        stream.Position = 0;
        _excel.ReadRows<Person>(stream).First().Email.Should().Be(" one & <two> _x0041_ ");
        stream.Position = 0;
        using var book = new XLWorkbook(stream);
        var sheet = book.Worksheet(1);
        sheet.Cell("A2").IsEmpty().Should().BeTrue();
        sheet.Cell("B2").GetDouble().Should().Be(0);
        sheet.Cell("C2").GetString().Should().Be(" one & <two> _x0041_ ");
        sheet.Cell("C3").GetString().Should().Be("last");
    }

    [Test]
    public void Truncated_worksheet_is_not_accepted_as_complete()
    {
        using var stream = new MemoryStream();
        _excel.Write<Person>([new() { Age = 1 }], stream);
        ReplaceSheet(stream, xml => xml.Replace("</worksheet>", ""));
        System.Action read = () => _excel.ReadRows<Person>(stream).ToList();
        read.Should().Throw<XmlException>();
    }

    [Test]
    public void Reads_adjacent_hex_escapes_without_decoding_the_result_twice()
    {
        using var stream = new MemoryStream();
        _excel.Write<Person>([new() { Name = "placeholder" }], stream);
        ReplaceSheet(stream, xml => xml.Replace("placeholder", "_x0041__x00eF__x005F_x0042__xGGGG_"));
        _excel.ReadRows<Person>(stream).Single().Name.Should().Be("A\u00ef_x0042__xGGGG_");
    }

    private static void ReplaceSheet(MemoryStream stream, System.Func<string, string> change)
    {
        stream.Position = 0;
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, true))
        {
            const string path = "xl/worksheets/sheet1.xml";
            var sheet = archive.GetEntry(path)!;
            string xml;
            using (var reader = new StreamReader(sheet.Open()))
                xml = reader.ReadToEnd();
            string updated = change(xml);
            updated.Should().NotBe(xml);
            sheet.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(path).Open());
            writer.Write(updated);
        }
        stream.Position = 0;
    }
}
