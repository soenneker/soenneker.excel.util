using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading;
using AwesomeAssertions;
using ClosedXML.Excel;
using Microsoft.Extensions.Logging.Abstractions;
using Soenneker.Excel.Util.Tests.Dtos;

namespace Soenneker.Excel.Util.Tests;

public class StreamingTests
{
    private readonly ExcelUtil _excel = new(NullLogger<ExcelUtil>.Instance);

    [Test]
    public void Output_is_readable_by_ClosedXML_and_preserves_literal_text()
    {
        using var stream = new MemoryStream();
        var person = new Person { Name = " =A1 & <hi> 😀 ", Age = 42, Email = "a@example.com" };
        _excel.Write([person], stream, "R&D");
        stream.Position = 0;
        using var book = new XLWorkbook(stream);
        var sheet = book.Worksheet("R&D");
        sheet.Cell("C1").GetString().Should().Be("Email Address");
        sheet.Cell("A2").GetString().Should().Be(person.Name);
        sheet.Cell("B2").GetDouble().Should().Be(42);
        sheet.Cell("C2").GetString().Should().Be(person.Email);
    }

    [Test]
    public void Text_rows_preserve_sparse_positions_and_formats_and_identify_formulas()
    {
        using var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, true))
        {
            void Add(string path, string content)
            {
                using var writer = new StreamWriter(zip.CreateEntry(path).Open());
                writer.Write(content);
            }

            Add("xl/workbook.xml", """<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr date1904="1"/><sheets><sheet name="Data" r:id="a"/></sheets></workbook>""");
            Add("xl/_rels/workbook.xml.rels", """
                <Relationships>
                  <Relationship Id="a" Target="worksheets/data.xml"/>
                  <Relationship Id="b" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
                </Relationships>
                """);
            Add("xl/styles.xml", """
                <styleSheet><numFmts><numFmt numFmtId="164" formatCode="00000"/></numFmts>
                <cellXfs><xf numFmtId="0"/><xf numFmtId="164"/><xf numFmtId="14"/></cellXfs></styleSheet>
                """);
            Add("xl/worksheets/data.xml", """
                <worksheet><sheetData>
                <row r="3"><c r="B3" s="1"><v>1234</v></c><c r="AA3" s="2"><v>1.5</v></c></row>
                <row r="7"><c r="A7"><f>1+2</f><v>3</v></c></row>
                <row r="8"><c r="A8"><f/></c></row>
                </sheetData></worksheet>
                """);
        }

        stream.Position = 0;
        var rows = _excel.ReadTextRows(stream).ToList();
        rows.Select(row => row.Number).Should().Equal(3, 7, 8);
        rows[0].Cells[2].Should().Be("01234");
        rows[0].Cells[27].Should().Be("1904-01-02");
        rows.Select(row => row.HasFormula).Should().Equal(false, true, true);
        stream.CanRead.Should().BeTrue();
    }

    [Test]
    public void Round_trip_preserves_escaped_text_and_nullable_scalars()
    {
        using var stream = new MemoryStream();
        var data = new ScalarRow
        {
            Text = " =1+2\r\n_x0041_\u0001 & < > \t😀 ", Flag = true, Amount = 123456789012345.987654321m,
            Id = long.MaxValue, When = DateTimeOffset.Now, Day = new DateOnly(2024, 2, 29), At = new TimeOnly(1, 2, 3),
            Duration = TimeSpan.FromDays(1.5), Key = Guid.NewGuid(), Ratio = 1.23456789012345
        };
        _excel.Write([data, new ScalarRow { Text = "next", Flag = false }], stream);
        stream.Position = 0;
        var actual = _excel.ReadRows<ScalarRow>(stream).ToList();
        actual[0].Should().Be(data);
        actual[1].Should().Be(new ScalarRow { Text = "next", Flag = false });
        stream.CanRead.Should().BeTrue();
    }

    [Test]
    public void Reads_named_sheet_sparse_cells_and_first_duplicate_header()
    {
        using var stream = new MemoryStream();
        using (var book = new XLWorkbook())
        {
            book.AddWorksheet("Other");
            var sheet = book.AddWorksheet("People");
            sheet.Cell("B3").Value = "Name";
            sheet.Cell("AA3").Value = "Age";
            sheet.Cell("AB3").Value = "Name";
            sheet.Cell("B5").Value = "Alice";
            sheet.Cell("AA5").Value = 42;
            sheet.Cell("AB5").Value = "Wrong";
            sheet.Cell("AA7").Value = 2;
            book.SaveAs(stream);
        }
        stream.Position = 0;
        var actual = _excel.ReadRows<Person>(stream, "People").ToList();
        actual.Should().HaveCount(2);
        actual[0].Name.Should().Be("Alice");
        actual[0].Age.Should().Be(42);
        actual[1].Name.Should().BeEmpty();
        actual[1].Age.Should().Be(2);

        stream.Position = 0;
        var rows = _excel.ReadTextRows(stream, "People").ToList();
        rows.Select(row => row.Number).Should().Equal(3, 5, 7);
        rows[0].Cells[2].Should().Be("Name");
        rows[0].Cells[28].Should().Be("Name");
        rows[1].Cells[2].Should().Be("Alice");
    }

    [Test]
    [Arguments(0)]
    [Arguments(35)]
    public void Reads_rich_inline_text_cached_formulas_and_1904_dates(int extraRuns)
    {
        using var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, true))
        {
            void Add(string path, string content)
            {
                using var writer = new StreamWriter(zip.CreateEntry(path).Open());
                writer.Write(content);
            }

            Add("xl/workbook.xml", """<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr date1904="1"/><sheets><sheet name="Sheet1" r:id="abc"/></sheets></workbook>""");
            Add("xl/_rels/workbook.xml.rels", """<Relationships><Relationship Id="abc" Target="/xl/worksheets/other.xml"/></Relationships>""");
            string runs = string.Concat(Enumerable.Repeat("<r><t>_x0041_</t></r>", extraRuns));
            Add("xl/worksheets/other.xml", $"""
                <worksheet><sheetData>
                <row><c t="inlineStr"><is><t>Label</t></is></c><c t="inlineStr"><is><t>Timestamp</t></is></c><c t="inlineStr"><is><t>Amount</t></is></c></row>
                <row><c t="inlineStr"><is><r><t>Hello </t></r><r><t>there</t></r><rPh><t>skip</t></rPh>{runs}</is></c><c><v>1.5</v></c><c><f>2+3</f><v>5</v></c></row>
                </sheetData></worksheet>
                """);
        }
        stream.Position = 0;
        var row = _excel.ReadRows<Measurement>(stream).Single();
        row.Label.Should().Be("Hello there" + new string('A', extraRuns));
        row.Amount.Should().Be(5);
        row.Timestamp.Should().Be(new DateTime(1904, 1, 2, 12, 0, 0));
    }

    [Test]
    public void Can_stop_between_rows_and_cancel_without_closing_the_stream()
    {
        using var stream = new MemoryStream();
        using var cancellation = new CancellationTokenSource();
        _excel.Write([new Person { Age = 5 }, new Person { Age = 6 }], stream);
        stream.Position = 0;
        using var rows = _excel.ReadRows<Person>(stream, cancellationToken: cancellation.Token).GetEnumerator();
        rows.MoveNext().Should().BeTrue();
        cancellation.Cancel();
        Action next = () => rows.MoveNext();
        next.Should().Throw<OperationCanceledException>();
        stream.CanRead.Should().BeTrue();
        Action write = () => _excel.Write(Array.Empty<Person>(), stream, cancellationToken: cancellation.Token);
        write.Should().Throw<OperationCanceledException>();
    }
}
