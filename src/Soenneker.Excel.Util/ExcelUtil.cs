using Soenneker.Utils.MemoryStream;
using Soenneker.Utils.File.Abstract;
using Microsoft.Extensions.Logging.Abstractions;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.IO;
using System.IO.Compression;
using System.Threading;
using Microsoft.Extensions.Logging;
using Soenneker.Excel.Util.Abstract;

namespace Soenneker.Excel.Util;

public sealed class ExcelUtil(ILogger<ExcelUtil> logger, IFileUtil fileUtil) : IExcelUtil
{
    public ExcelUtil(ILogger<ExcelUtil> logger) : this(logger, new Soenneker.Utils.File.FileUtil(NullLogger<Soenneker.Utils.File.FileUtil>.Instance, new MemoryStreamUtil()))
    {
    }

    public IEnumerable<ExcelTextRow> ReadTextRows(Stream input, string? sheetName = null, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        using var archive = new ZipArchive(input, ZipArchiveMode.Read, leaveOpen: true);
        using var reader = new WorksheetReader<object>(archive, sheetName, cancellationToken, readStyles: true);
        foreach (ExcelTextRow row in reader.ReadTextRows())
            yield return row;
    }

    [RequiresDynamicCode("Reading arbitrary collection properties can require runtime generic instantiations.")]
    public List<T> Read<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string filePath, string sheetName = "Sheet1") where T : new()
    {
        if (logger.IsEnabled(LogLevel.Debug))
            logger.LogDebug("Reading worksheet {sheet} from {path}", sheetName, filePath);

        using FileStream input = fileUtil.OpenRead(filePath);
        using var archive = new ZipArchive(input, ZipArchiveMode.Read);
        using var reader = new WorksheetReader<T>(archive, sheetName, default);
        return reader.ReadAll();
    }

    [RequiresDynamicCode("Reading arbitrary collection properties can require runtime generic instantiations.")]
    public IEnumerable<T> ReadRows<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        Stream input, string sheetName = "Sheet1", CancellationToken cancellationToken = default) where T : new()
    {
        cancellationToken.ThrowIfCancellationRequested();
        using var archive = new ZipArchive(input, ZipArchiveMode.Read, leaveOpen: true);
        using var reader = new WorksheetReader<T>(archive, sheetName, cancellationToken);
        while (reader.TryRead(out T item))
            yield return item;
    }

    public void Write<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(List<T> objects, string filePath, string sheetName = "Sheet1") =>
        Write(objects, filePath, CompressionLevel.Fastest, sheetName);

    public void Write<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        List<T> objects, string filePath, CompressionLevel compression, string sheetName = "Sheet1")
    {
        if (logger.IsEnabled(LogLevel.Debug))
            logger.LogDebug("Writing worksheet {sheet} to {path}", sheetName, filePath);

        WorkbookWriter.Validate<T>(objects, sheetName, compression);
        using FileStream output = fileUtil.OpenWrite(filePath);
        WorkbookWriter.Write(objects, output, sheetName, compression, default);
    }

    public void Write<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        IEnumerable<T> objects, Stream output, string sheetName = "Sheet1", CancellationToken cancellationToken = default) =>
        Write(objects, output, CompressionLevel.Fastest, sheetName, cancellationToken);

    public void Write<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        IEnumerable<T> objects, Stream output, CompressionLevel compression, string sheetName = "Sheet1", CancellationToken cancellationToken = default)
    {
        WorkbookWriter.Validate<T>(objects, sheetName, compression);
        WorkbookWriter.Write(objects, output, sheetName, compression, cancellationToken);
    }
}
