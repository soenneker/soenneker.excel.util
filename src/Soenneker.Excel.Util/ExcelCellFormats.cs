using System;
using System.Collections.Generic;
using System.Globalization;
using System.Xml;

namespace Soenneker.Excel.Util;

internal sealed class ExcelCellFormats
{
    private readonly Dictionary<int, string> _custom = [];
    private readonly List<int> _styles = [];

    internal void Load(XmlReader xml)
    {
        int formatsDepth = -1;
        while (xml.Read())
        {
            if (xml.LocalName == "cellXfs")
                formatsDepth = xml.NodeType == XmlNodeType.Element && !xml.IsEmptyElement ? xml.Depth : -1;
            if (xml.NodeType != XmlNodeType.Element)
                continue;
            if (xml.LocalName == "numFmt" && xml.GetAttribute("numFmtId") is { } id && xml.GetAttribute("formatCode") is { } code)
                _custom[XmlConvert.ToInt32(id)] = code;
            if (formatsDepth >= 0 && xml.Depth == formatsDepth + 1 && xml.LocalName == "xf")
                _styles.Add(xml.GetAttribute("numFmtId") is { } format ? XmlConvert.ToInt32(format) : 0);
        }
    }

    internal string Format(string raw, int style, bool date1904)
    {
        if ((uint)style >= _styles.Count || _styles[style] == 0 ||
            !double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double number))
            return raw;

        int id = _styles[style];
        _custom.TryGetValue(id, out string? code);
        if (id is >= 14 and <= 17 or 22 or >= 27 and <= 36 or >= 50 and <= 58 || IsDate(code))
        {
            double serial = number + (date1904 ? 1462 : number < 60 ? 1 : 0);
            return DateTime.FromOADate(serial).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        }

        if (code is { Length: > 0 and <= 64 } && code.Contains('0') && !code.AsSpan().ContainsAnyExcept('0', '-'))
            return number.ToString(code, CultureInfo.InvariantCulture);
        return raw;
    }

    private static bool IsDate(string? code)
    {
        if (code == null)
            return false;
        bool literal = false;
        bool bracket = false;
        for (int i = 0; i < code.Length; i++)
        {
            char c = code[i];
            if (c == '"') literal = !literal;
            else if (!literal && c == '[') bracket = true;
            else if (!literal && c == ']') bracket = false;
            else if (literal || bracket) continue;
            else if (c is '\\' or '_' or '*') i++;
            else if (c == ';') break;
            else if (c is 'y' or 'Y' or 'd' or 'D') return true;
        }
        return false;
    }
}
