using System;
using System.Globalization;
using System.Threading.Tasks;
using Soenneker.Utils.File.Abstract;
using Soenneker.Excel.Util.Abstract;
using Soenneker.Tests.HostedUnit;
using System.Collections.Generic;
using System.IO;
using AwesomeAssertions;
using Soenneker.Excel.Util.Tests.Dtos;
using ClosedXML.Excel;
using System.Threading;

namespace Soenneker.Excel.Util.Tests;

[ClassDataSource<Host>(Shared = SharedType.PerTestSession)]
public class ExcelUtilTests : HostedUnitTest
{
    private readonly IFileUtil _fileUtil;

    private readonly IExcelUtil _excelUtil;

    public ExcelUtilTests(Host host) : base(host)
    {
        _fileUtil = Resolve<IFileUtil>(true);
        _excelUtil = Resolve<IExcelUtil>(true);
    }

    [Test]
    public void Struct_round_trip_preserves_culture_independent_values_and_text()
    {
        string path = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid()}.xlsx");
        CultureInfo previous = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("fr-FR");
            var original = new Measurement { Amount = 12.5m, Label = "  raw  ", Timestamp = DateTime.UtcNow };
            _excelUtil.Write<Measurement>([original], path);
            _excelUtil.Read<Measurement>(path).Should().ContainSingle().Which.Should().Be(original);
            using var workbook = new XLWorkbook();
            var sheet = workbook.AddWorksheet("Sheet1");
            sheet.Cell("C2").Value = "Amount";
            sheet.Cell("C3").Value = 12.5;
            workbook.SaveAs(path);
            _excelUtil.Read<Measurement>(path)[0].Amount.Should().Be(12.5m);
        }
        finally
        {
            CultureInfo.CurrentCulture = previous;
            File.Delete(path);
        }
    }

    [Test]
    public void Default()
    {

    }

    [Test]
    public async ValueTask Write_And_Read_ShouldPreserveData(CancellationToken cancellationToken)
    {
        // Arrange
        var people = new List<Person>
        {
            new() { Name = "Alice", Age = 30, Email = "alice@example.com" },
            new() { Name = "Bob", Age = 25, Email = "bob@example.com" }
        };

        string filePath = Path.Combine(Path.GetTempPath(), $"test_{Path.GetRandomFileName()}.xlsx");

        try
        {
            // Act
            _excelUtil.Write(people, filePath);
            var readBack = _excelUtil.Read<Person>(filePath);

            // Assert
            readBack.Should().HaveCount(2);
            readBack[0].Name.Should().Be("Alice");
            readBack[0].Age.Should().Be(30);
            readBack[0].Email.Should().Be("alice@example.com");

            readBack[1].Name.Should().Be("Bob");
            readBack[1].Age.Should().Be(25);
            readBack[1].Email.Should().Be("bob@example.com");
        }
        finally
        {
            if ((await _fileUtil.Exists(filePath)))
                await _fileUtil.Delete(filePath);
        }
    }

    [Test]
    public async ValueTask Read_EmptyWorksheet_ReturnsEmptyList(CancellationToken cancellationToken)
    {
        string filePath = Path.Combine(Path.GetTempPath(), $"test_{Path.GetRandomFileName()}.xlsx");

        try
        {
            using (var workbook = new XLWorkbook())
            {
                workbook.Worksheets.Add("Sheet1");
                workbook.SaveAs(filePath);
            }

            List<Person> readBack = _excelUtil.Read<Person>(filePath);

            readBack.Should().BeEmpty();
        }
        finally
        {
            if ((await _fileUtil.Exists(filePath)))
                await _fileUtil.Delete(filePath);
        }
    }
}
