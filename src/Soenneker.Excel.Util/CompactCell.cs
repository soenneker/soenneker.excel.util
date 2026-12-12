namespace Soenneker.Excel.Util;

internal readonly record struct CompactCell(int Column, char Type, int Offset, int Length);
