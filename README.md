[![](https://img.shields.io/nuget/v/soenneker.excel.util.svg?style=for-the-badge)](https://www.nuget.org/packages/soenneker.excel.util/)
[![](https://img.shields.io/github/actions/workflow/status/soenneker/soenneker.excel.util/publish-package.yml?style=for-the-badge)](https://github.com/soenneker/soenneker.excel.util/actions/workflows/publish-package.yml)
[![](https://img.shields.io/nuget/dt/soenneker.excel.util.svg?style=for-the-badge)](https://www.nuget.org/packages/soenneker.excel.util/)
[![](https://img.shields.io/github/actions/workflow/status/soenneker/soenneker.excel.util/codeql.yml?label=CodeQL&style=for-the-badge)](https://github.com/soenneker/soenneker.excel.util/actions/workflows/codeql.yml)

# Soenneker.Excel.Util

Maps rows in an `.xlsx` worksheet to strongly typed objects and streams objects to a new workbook using .NET ZIP and XML APIs.

## Install

```bash
dotnet add package Soenneker.Excel.Util
```

## Define a row type

```csharp
using Soenneker.Excel.Util.Attributes;

public sealed class Person
{
    public string Name { get; set; } = "";
    public int Age { get; set; }

    [ExcelColumn("Email Address")]
    public string Email { get; set; } = "";
}
```

Public instance properties must have public getters and setters and cannot be indexers. By default the header must exactly match the property name. `ExcelColumnAttribute` supplies a different exact header.

## Register and use

```csharp
using Microsoft.Extensions.DependencyInjection;
using Soenneker.Excel.Util.Abstract;
using Soenneker.Excel.Util.Registrars;

var services = new ServiceCollection();
services.AddLogging();
services.AddExcelUtilAsSingleton();

using ServiceProvider provider = services.BuildServiceProvider();
IExcelUtil excel = provider.GetRequiredService<IExcelUtil>();

var people = new List<Person>
{
    new() { Name = "Alice", Age = 30, Email = "alice@example.com" },
    new() { Name = "Bob", Age = 25, Email = "bob@example.com" }
};

excel.Write(people, @"C:\exports\people.xlsx", "People");

List<Person> imported = excel.Read<Person>(@"C:\exports\people.xlsx", "People");
```

`AddExcelUtilAsSingleton()` and `AddExcelUtilAsScoped()` register the same stateless utility with different DI lifetimes. Each operation creates and disposes its own workbook; no workbook or file handle is retained by the service.

## Mapping behavior

- The first used row is treated as the header row. Each subsequent used row creates one `T`.
- Header matching is ordinal and case-sensitive. Extra columns are ignored; a missing mapped column or blank cell leaves the property's constructor/default value unchanged.
- Duplicate worksheet headers resolve to the first matching column.
- The writer emits booleans and common numbers as native Excel values. It uses invariant text for decimals, 64-bit integers and temporal values to preserve precision. It writes strings as literal text.
- The reader uses cached formula results and supports shared and inline strings. Numeric cells mapped to date or time properties are interpreted as Excel serials. Cell styling and formula calculation are outside this API.
- An empty worksheet returns an empty list. A missing file, missing worksheet or malformed workbook can throw. Blank cells and unparseable primitive text leave the property at its initial value.

## Stream rows

```csharp
using var input = File.OpenRead("people.xlsx");
using var output = File.Create("adults.xlsx");
var rows = excel.ReadRows<Person>(input, "People", cancellationToken);
excel.Write(rows.Where(person => person.Age >= 18), output, "Adults", cancellationToken);
```

The synchronous stream overloads leave both streams open. Keep the input open while enumerating. The reader retains the shared string table. A non-seekable input also requires buffering the archive. Apply file size and decompression limits to untrusted uploads.

`Write` creates a single-sheet workbook and overwrites the destination file. Use a separate temporary file and atomic replacement when the original must survive an error or cancellation. Only ZIP-based `.xlsx` files are supported.

The reader uses a pooled buffer for compact rows. If it encounters an unsupported layout, such as a formula, a row over 128 cells or a row larger than the buffer, it reopens the worksheet with `XmlReader` and skips the rows already returned. This can add a second pass over part of the XML.

## Compression

Both file and stream writers default to `CompressionLevel.Fastest`. Choose `Optimal` to trade more CPU time for a smaller file.

```csharp
excel.Write(people, "people.xlsx", System.IO.Compression.CompressionLevel.Optimal, "People");
```

## Benchmarks

Run `dotnet run -c Release --project benchmarks/Soenneker.Excel.Util.Benchmarks -- 10000 7` for 10,000 rows and seven measured rounds. Append `inline` to compare readers on a workbook with inline strings. The default input uses shared strings.

The harness verifies the mapped rows before timing, then reports median elapsed time and process-wide managed allocations per operation. It measures typed list reads and file writes, including compression. The libraries use their own output representations and compression settings. ExcelDataReader participates in reads and checks each writer's output.
