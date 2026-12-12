using System.IO.Compression;
using System.Diagnostics.CodeAnalysis;
using System.Collections.Generic;

namespace Soenneker.Excel.Util.Abstract;

/// <summary>
/// Reads and writes Excel worksheets by mapping columns to public, readable and writable properties.
/// </summary>
public interface IExcelUtil
{
    /// <summary>
    /// Streams nonempty rows including headers from the named sheet or the first sheet when omitted.
    /// Row and column numbers are one-based. Text retains whitespace, dates use yyyy-MM-dd and
    /// integer zero masks preserve leading zeros. Formulas are flagged and never evaluated.
    /// The caller owns the input stream.
    /// </summary>
    IEnumerable<ExcelTextRow> ReadTextRows(System.IO.Stream input, string? sheetName = null,
        System.Threading.CancellationToken cancellationToken = default);

    /// <summary>
    /// Reads data from an Excel worksheet and maps it to a list of objects of type <typeparamref name="T"/>.
    /// </summary>
    /// <typeparam name="T">The type of objects to map the Excel data to. Must have a parameterless constructor.</typeparam>
    /// <param name="filePath">The full path to the Excel file to read.</param>
    /// <param name="sheetName">The exact name of the worksheet to read. Defaults to <c>Sheet1</c>.</param>
    /// <returns>Objects populated from the worksheet rows after the header row, or an empty list when the worksheet is empty.</returns>
    [RequiresDynamicCode("Reading arbitrary collection properties can require runtime generic instantiations.")]
    List<T> Read<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string filePath, string sheetName = "Sheet1") where T : new();

    /// <summary>
    /// Writes a list of objects to an Excel worksheet.
    /// </summary>
    /// <typeparam name="T">The type of objects to write to the Excel file.</typeparam>
    /// <param name="objects">The list of objects to write.</param>
    /// <param name="filePath">The full path to the Excel file to create or overwrite.</param>
    /// <param name="sheetName">The name of the worksheet to create. Defaults to <c>Sheet1</c>.</param>
    void Write<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(List<T> objects, string filePath, string sheetName = "Sheet1");

    /// <summary>
    /// Lazily reads mapped rows from a named .xlsx worksheet. Keep the input open during enumeration.
    /// Seekable streams avoid buffering the archive. The caller owns the stream.
    /// </summary>
    [RequiresDynamicCode("Reading arbitrary collection properties can require runtime generic instantiations.")]
    IEnumerable<T> ReadRows<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        System.IO.Stream input, string sheetName = "Sheet1", System.Threading.CancellationToken cancellationToken = default) where T : new();

    /// <summary>
    /// Writes a single .xlsx worksheet in one pass to an empty stream and leaves it open.
    /// </summary>
    void Write<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        IEnumerable<T> objects, System.IO.Stream output, string sheetName = "Sheet1", System.Threading.CancellationToken cancellationToken = default);

    /// <summary>
    /// Creates an .xlsx file with the specified worksheet compression. Use <see cref="CompressionLevel.Optimal"/>
    /// for smaller workbooks or <see cref="CompressionLevel.Fastest"/> for throughput (the default overload).
    /// </summary>
    void Write<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        List<T> objects, string filePath, CompressionLevel compression, string sheetName = "Sheet1");

    /// <summary>
    /// Streams an .xlsx workbook with the specified worksheet compression and leaves the output open.
    /// </summary>
    void Write<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        IEnumerable<T> objects, System.IO.Stream output, CompressionLevel compression, string sheetName = "Sheet1",
        System.Threading.CancellationToken cancellationToken = default);
}
