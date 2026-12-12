using System.Collections.Generic;

namespace Soenneker.Excel.Util;

/// <summary>A sparse worksheet row with one-based column keys.</summary>
public sealed record ExcelTextRow(int Number, IReadOnlyDictionary<int, string> Cells, bool HasFormula);
