using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Threading;
using System.Xml;

namespace Soenneker.Excel.Util;

internal static class WorkbookWriter
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PackageRel = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly UTF8Encoding Utf8 = new(false, true);
    private static readonly XmlWriterSettings WorkbookSettings = new() { Encoding = Utf8 };

    private static readonly byte[] ContentTypes = Utf8.GetBytes("""
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
              <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
              <Default Extension="xml" ContentType="application/xml"/>
              <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
              <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
            </Types>
            """);
    private static readonly byte[] PackageRelationships = Utf8.GetBytes($"""<Relationships xmlns="{PackageRel}"><Relationship Id="rId1" Type="{Rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>""");
    private static readonly byte[] WorkbookRelationships = Utf8.GetBytes($"""<Relationships xmlns="{PackageRel}"><Relationship Id="rId1" Type="{Rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>""");

    internal static void Validate<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(IEnumerable<T> objects, string name, CompressionLevel compression)
    {
        if (!Enum.IsDefined(compression))
            throw new ArgumentOutOfRangeException(nameof(compression));
        ArgumentNullException.ThrowIfNull(objects);
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (name.Length > 31 || name.AsSpan().ContainsAny("[]:*?/\\") || name[0] == '\'' || name[^1] == '\'')
            throw new ArgumentException("Invalid Excel worksheet name.", nameof(name));
        XmlConvert.VerifyXmlChars(name);
        if (ExcelColumn<T>.Columns.Length > 16384)
            throw new ArgumentException("Excel allows at most 16,384 columns.", nameof(objects));
        if (objects is ICollection<T> { Count: >= 1048576 })
            throw new ArgumentException("Excel allows at most 1,048,575 data rows plus the header.", nameof(objects));
    }

    internal static void Write<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        IEnumerable<T> objects, Stream output, string name, CompressionLevel compression, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        using var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true);
        Part(zip, "[Content_Types].xml", ContentTypes);
        Part(zip, "_rels/.rels", PackageRelationships);
        Part(zip, "xl/_rels/workbook.xml.rels", WorkbookRelationships);
        using (Stream workbook = zip.CreateEntry("xl/workbook.xml", CompressionLevel.Fastest).Open())
        using (XmlWriter xml = XmlWriter.Create(workbook, WorkbookSettings))
        {
            xml.WriteStartElement("workbook", Main);
            xml.WriteStartElement("sheets", Main);
            xml.WriteStartElement("sheet", Main);
            xml.WriteAttributeString("name", name);
            xml.WriteAttributeString("sheetId", "1");
            xml.WriteAttributeString("r", "id", Rel, "rId1");
            xml.WriteEndElement();
            xml.WriteEndElement();
            xml.WriteEndElement();
        }

        using Stream sheet = zip.CreateEntry("xl/worksheets/sheet1.xml", compression).Open();
        int bufferSize = objects switch
        {
            ICollection<T> { Count: <= 64 } => 1024,
            ICollection<T> { Count: <= 1024 } => 4096,
            _ => 16384
        };
        using var writer = new StreamWriter(sheet, Utf8, bufferSize);
        writer.Write($"""<worksheet xmlns="{Main}"><sheetData><row>""");
        ExcelColumn<T>[] columns = ExcelColumn<T>.Columns;
        // Dense rows always emit a cell (including blanks) for each column.
        // Sequential row and cell references are implicit in SpreadsheetML.
        foreach (ExcelColumn<T> column in columns)
        {
            writer.Write("<c");
            Text(writer, column.Name);
        }
        writer.Write("</row>");

        int row = 1;
        foreach (T item in objects)
        {
            token.ThrowIfCancellationRequested();
            if (++row > 1048576)
                throw new InvalidDataException("Worksheet exceeds Excel's row limit.");

            writer.Write("<row>");
            for (int i = 0; i < columns.Length; i++)
            {
                writer.Write("<c");
                columns[i].Write(writer, item);
            }
            writer.Write("</row>");
        }
        writer.Write("</sheetData></worksheet>");
    }

    private static void Part(ZipArchive archive, string path, ReadOnlySpan<byte> content)
    {
        using Stream stream = archive.CreateEntry(path, CompressionLevel.Fastest).Open();
        stream.Write(content);
    }

    internal static void Text(StreamWriter writer, string? text)
    {
        if (string.IsNullOrEmpty(text))
        {
            writer.Write("/>");
            return;
        }
        if (text.Length > 32767)
            throw new InvalidDataException("Excel cell text exceeds 32,767 characters.");

        ExcelText.Write(writer, text);
    }
}
