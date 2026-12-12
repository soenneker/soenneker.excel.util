using System.IO.Compression;
using System.Diagnostics;
using System.Globalization;
using ClosedXML.Excel;
using ExcelDataReader;
using Microsoft.Extensions.Logging.Abstractions;
using MiniExcelLibs;
using Soenneker.Excel.Util;
using Sylvan.Data;
using Sylvan.Data.Excel;

System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
int count = args.Length > 0 ? int.Parse(args[0]) : 10000;
int rounds = args.Length > 1 ? int.Parse(args[1]) : 7;
if (count is < 1 or > 1048575 || rounds < 1 || rounds % 2 == 0)
    throw new ArgumentException("Supply a valid data row count and an odd, positive number of rounds.");
var excel = new ExcelUtil(NullLogger<ExcelUtil>.Instance);
var rows = Enumerable.Range(1, count).Select(i => new Entry
{
    Id = i, Name = $"Contact {i} & Co", Amount = i * 0.125, Active = i % 3 == 0, Region = $"Region {i % 12}"
}).ToList();
string folder = Directory.CreateTempSubdirectory("excel-bench-").FullName;
string source = Path.Combine(folder, "input.xlsx");
string output = Path.Combine(folder, "output.xlsx");

try
{
    bool inline = args.Length > 2 && args[2] == "inline";
    if (inline)
        excel.Write(rows, source);
    else
        WriteClosed(source);
    Console.WriteLine($"{count:N0} rows x 5 columns, {rounds} measured rounds, {(inline ? "inline" : "shared")} strings, .NET {Environment.Version}, {Environment.OSVersion}");
    Console.WriteLine("Operation,Library,Median ms,Median allocated MiB,File KiB");
    Read("Soenneker", () => excel.Read<Entry>(source));
    Read("Sylvan", ReadSylvan);
    Read("ExcelDataReader", () => ReadExcelData(source));
    Read("MiniExcel", () => MiniExcel.Query<Entry>(source).ToList());
    Read("ClosedXML", ReadClosed);
    if (inline)
        return;

    Write("Soenneker", () => excel.Write(rows, output));
    Write("Soenneker (Optimal)", () => excel.Write(rows, output, CompressionLevel.Optimal));
    Write("Sylvan", () =>
    {
        using var reader = rows.AsDataReader();
        using var writer = ExcelDataWriter.Create(output);
        writer.Write(reader, "Sheet1");
    });
    Write("MiniExcel", () => MiniExcel.SaveAs(output, rows));
    Write("ClosedXML", () => WriteClosed(output));
}
finally
{
    File.Delete(source);
    File.Delete(output);
    Directory.Delete(folder);
}

void Read(string library, Func<List<Entry>> action)
{
    Verify(action(), library);
    Measure("Read", library, () => GC.KeepAlive(action()), source);
}

void Write(string library, Action action)
{
    File.Delete(output);
    action();
    Verify(ReadExcelData(output), library);
    Measure("Write", library, action, output);
}

void Verify(List<Entry> actual, string library)
{
    if (!rows.SequenceEqual(actual))
        throw new InvalidDataException($"{library}: {actual.Count} rows, first mismatch: {rows.Zip(actual).FirstOrDefault(pair => pair.First != pair.Second)}");
}

void Measure(string operation, string library, Action action, string path)
{
    var elapsed = new double[rounds];
    var bytes = new long[rounds];
    for (int i = -1; i < rounds; i++)
    {
        if (operation == "Write")
            File.Delete(path);
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        long before = GC.GetTotalAllocatedBytes(true);
        long start = Stopwatch.GetTimestamp();
        action();
        double duration = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
        long allocated = GC.GetTotalAllocatedBytes(true) - before;
        if (i >= 0)
        {
            elapsed[i] = duration;
            bytes[i] = allocated;
        }
    }
    Array.Sort(elapsed);
    Array.Sort(bytes);
    Console.WriteLine($"{operation},{library},{elapsed[rounds / 2]:F2},{bytes[rounds / 2] / 1048576d:F3},{new FileInfo(path).Length / 1024d:F1}");
}

List<Entry> ReadExcelData(string path)
{
    using var stream = File.OpenRead(path);
    using var reader = ExcelReaderFactory.CreateOpenXmlReader(stream);
    if (!reader.Read() || reader.GetString(0) != "Id" || reader.GetString(1) != "Name" || reader.GetString(2) != "Amount" ||
        reader.GetString(3) != "Active" || reader.GetString(4) != "Region")
        throw new InvalidDataException("Unexpected column headers.");
    var result = new List<Entry>();
    while (reader.Read())
        result.Add(new Entry
        {
            Id = Convert.ToInt32(reader.GetValue(0)), Name = reader.GetString(1), Amount = Convert.ToDouble(reader.GetValue(2)),
            Active = Convert.ToBoolean(reader.GetValue(3)), Region = reader.GetString(4)
        });
    return result;
}

List<Entry> ReadSylvan()
{
    using var reader = Sylvan.Data.Excel.ExcelDataReader.Create(source);
    var result = new List<Entry>();
    while (reader.Read())
        result.Add(new Entry
        {
            Id = reader.GetInt32(0), Name = reader.GetString(1), Amount = reader.GetDouble(2),
            Active = reader.GetBoolean(3), Region = reader.GetString(4)
        });
    return result;
}

List<Entry> ReadClosed()
{
    using var workbook = new XLWorkbook(source);
    var sheet = workbook.Worksheet(1);
    var result = new List<Entry>();
    foreach (var row in sheet.RowsUsed().Skip(1))
        result.Add(new Entry
        {
            Id = row.Cell(1).GetValue<int>(), Name = row.Cell(2).GetString(), Amount = row.Cell(3).GetDouble(),
            Active = row.Cell(4).GetBoolean(), Region = row.Cell(5).GetString()
        });
    return result;
}

void WriteClosed(string path)
{
    using var workbook = new XLWorkbook();
    var sheet = workbook.AddWorksheet("Sheet1");
    sheet.Cell(1, 1).Value = "Id";
    sheet.Cell(1, 2).Value = "Name";
    sheet.Cell(1, 3).Value = "Amount";
    sheet.Cell(1, 4).Value = "Active";
    sheet.Cell(1, 5).Value = "Region";
    sheet.Cell(2, 1).InsertData(rows);
    workbook.SaveAs(path);
}
