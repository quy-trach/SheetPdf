using System.Globalization;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Template;

/// <summary>
/// Mutates OpenXML worksheet cells in strict row/column ascending order while preserving cell styles
/// and writing native Excel numeric, OADate, boolean, and shared-string representations.
/// </summary>
internal static class WorksheetMutator
{
    private static readonly HashSet<string> ElementsBeforeSheetData = new(StringComparer.Ordinal)
    {
        "sheetPr",
        "dimension",
        "sheetViews",
        "sheetFormatPr",
        "cols"
    };

    public static XElement GetOrCreateSheetData(XElement worksheetRoot, XNamespace ns)
    {
        XElement? existing = worksheetRoot.Element(ns + "sheetData");
        if (existing is not null)
        {
            return existing;
        }

        XElement newSheetData = new(ns + "sheetData");
        XElement? insertAfter = null;

        foreach (XElement child in worksheetRoot.Elements())
        {
            if (ElementsBeforeSheetData.Contains(child.Name.LocalName))
            {
                insertAfter = child;
            }
            else
            {
                break;
            }
        }

        if (insertAfter is not null)
        {
            insertAfter.AddAfterSelf(newSheetData);
        }
        else if (worksheetRoot.FirstNode is not null)
        {
            worksheetRoot.AddFirst(newSheetData);
        }
        else
        {
            worksheetRoot.Add(newSheetData);
        }

        return newSheetData;
    }

    public static void ClearStaleFormulaCaches(XElement sheetData, XNamespace ns)
    {
        XName rowName = ns + "row";
        XName cName = ns + "c";
        XName fName = ns + "f";
        XName vName = ns + "v";

        foreach (XElement rowEl in sheetData.Elements(rowName))
        {
            foreach (XElement cellEl in rowEl.Elements(cName))
            {
                if (cellEl.Element(fName) is null)
                {
                    continue;
                }

                if (string.Equals(cellEl.Attribute("t")?.Value, "e", StringComparison.Ordinal))
                {
                    cellEl.Attribute("t")?.Remove();
                }

                cellEl.Elements(vName).Remove();
            }
        }
    }

    public static XElement GetOrCreateCell(XElement sheetData, CellAddress address, XNamespace ns)
    {
        XElement rowEl = GetOrCreateRow(sheetData, address.Row, ns);
        XName cName = ns + "c";

        XElement? insertBefore = null;
        foreach (XElement existingCell in rowEl.Elements(cName))
        {
            string? rAttr = existingCell.Attribute("r")?.Value;
            if (!string.IsNullOrEmpty(rAttr) && CellAddress.TryParse(rAttr, out CellAddress existingAddr))
            {
                if (existingAddr.Column == address.Column)
                {
                    return existingCell;
                }

                if (existingAddr.Column > address.Column)
                {
                    insertBefore = existingCell;
                    break;
                }
            }
        }

        XElement newCell = new(cName, new XAttribute("r", address.ToRelativeString()));
        if (insertBefore is not null)
        {
            insertBefore.AddBeforeSelf(newCell);
        }
        else
        {
            rowEl.Add(newCell);
        }

        return newCell;
    }

    public static void WriteTypedValue(
        XElement cellElement,
        object? value,
        SharedStringTable sharedStrings,
        StyleSheetInfo styles,
        XDocument? stylesDoc,
        Dictionary<int, int> derivedDateStyles,
        ref bool stylesModified,
        CultureInfo formatCulture)
    {
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(cellElement);

        // Clear existing value/formula/inline children while retaining cell attributes such as r="..." and s="..."
        cellElement.Attribute("t")?.Remove();
        cellElement.Elements(ns + "f").Remove();
        cellElement.Elements(ns + "v").Remove();
        cellElement.Elements(ns + "is").Remove();

        if (value is null)
        {
            return;
        }

        switch (value)
        {
            case SharedStringItem richItem:
            {
                int idx = sharedStrings.AddItem(richItem);
                cellElement.SetAttributeValue("t", "s");
                cellElement.Add(new XElement(ns + "v", idx.ToString(CultureInfo.InvariantCulture)));
                return;
            }

            case string strVal:
            {
                int idx = sharedStrings.GetOrAddPlainString(strVal);
                cellElement.SetAttributeValue("t", "s");
                cellElement.Add(new XElement(ns + "v", idx.ToString(CultureInfo.InvariantCulture)));
                return;
            }

            case bool boolVal:
            {
                cellElement.SetAttributeValue("t", "b");
                cellElement.Add(new XElement(ns + "v", boolVal ? "1" : "0"));
                return;
            }

            case DateTime dtVal:
            {
                WriteOaDateCell(cellElement, dtVal, ns, sharedStrings, styles, stylesDoc, derivedDateStyles, ref stylesModified, formatCulture);
                return;
            }

            case DateTimeOffset dtoVal:
            {
                WriteOaDateCell(cellElement, dtoVal.DateTime, ns, sharedStrings, styles, stylesDoc, derivedDateStyles, ref stylesModified, formatCulture);
                return;
            }

            case DateOnly dateOnlyVal:
            {
                DateTime dt = dateOnlyVal.ToDateTime(TimeOnly.MinValue);
                WriteOaDateCell(cellElement, dt, ns, sharedStrings, styles, stylesDoc, derivedDateStyles, ref stylesModified, formatCulture);
                return;
            }

            case byte or sbyte or short or ushort or int or uint or long or ulong:
            {
                string numText = Convert.ToString(value, CultureInfo.InvariantCulture)!;
                cellElement.Add(new XElement(ns + "v", numText));
                return;
            }

            case decimal decVal:
            {
                cellElement.Add(new XElement(ns + "v", decVal.ToString(CultureInfo.InvariantCulture)));
                return;
            }

            case double dblVal:
            {
                if (double.IsNaN(dblVal) || double.IsInfinity(dblVal))
                {
                    int idx = sharedStrings.GetOrAddPlainString(dblVal.ToString(CultureInfo.InvariantCulture));
                    cellElement.SetAttributeValue("t", "s");
                    cellElement.Add(new XElement(ns + "v", idx.ToString(CultureInfo.InvariantCulture)));
                }
                else
                {
                    cellElement.Add(new XElement(ns + "v", dblVal.ToString("G17", CultureInfo.InvariantCulture)));
                }

                return;
            }

            case float fltVal:
            {
                if (float.IsNaN(fltVal) || float.IsInfinity(fltVal))
                {
                    int idx = sharedStrings.GetOrAddPlainString(fltVal.ToString(CultureInfo.InvariantCulture));
                    cellElement.SetAttributeValue("t", "s");
                    cellElement.Add(new XElement(ns + "v", idx.ToString(CultureInfo.InvariantCulture)));
                }
                else
                {
                    cellElement.Add(new XElement(ns + "v", fltVal.ToString("G9", CultureInfo.InvariantCulture)));
                }

                return;
            }

            default:
            {
                string text = value is IFormattable formattable
                    ? formattable.ToString(null, formatCulture)
                    : Convert.ToString(value, formatCulture) ?? string.Empty;

                int idx = sharedStrings.GetOrAddPlainString(text);
                cellElement.SetAttributeValue("t", "s");
                cellElement.Add(new XElement(ns + "v", idx.ToString(CultureInfo.InvariantCulture)));
                return;
            }
        }
    }

    public static void ExpandDimensionIfNeeded(XElement worksheetRoot, CellAddress address, XNamespace ns)
    {
        XElement? dimEl = worksheetRoot.Element(ns + "dimension");
        string? refText = dimEl?.Attribute("ref")?.Value;
        if (dimEl is null || string.IsNullOrEmpty(refText) || !CellRange.TryParse(refText, out CellRange currentRange))
        {
            return;
        }

        if (currentRange.Contains(address))
        {
            return;
        }

        int minRow = Math.Min(currentRange.Start.Row, address.Row);
        int maxRow = Math.Max(currentRange.End.Row, address.Row);
        int minCol = Math.Min(currentRange.Start.Column, address.Column);
        int maxCol = Math.Max(currentRange.End.Column, address.Column);

        CellRange expanded = new(new CellAddress(minRow, minCol), new CellAddress(maxRow, maxCol));
        dimEl.SetAttributeValue("ref", expanded.ToString());
    }

    public static void EnableFullCalcOnLoad(XDocument workbookDoc)
    {
        XElement? root = workbookDoc.Root;
        if (root is null)
        {
            return;
        }

        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(root);
        XElement? calcPr = root.Element(ns + "calcPr");
        if (calcPr is not null)
        {
            calcPr.SetAttributeValue("fullCalcOnLoad", "1");
            return;
        }

        // Insert before <extLst> (or after <definedNames>/<sheets>) to honor OOXML CT_Workbook element sequence
        XElement newCalcPr = new(ns + "calcPr", new XAttribute("fullCalcOnLoad", "1"));
        XElement? extLst = root.Element(ns + "extLst");
        if (extLst is not null)
        {
            extLst.AddBeforeSelf(newCalcPr);
        }
        else
        {
            root.Add(newCalcPr);
        }
    }

    public static void RemoveCalculationChain(XlsxPackage package, string workbookPartPath)
    {
        string relsPath = XlsxPackage.GetRelsPathForPart(workbookPartPath);
        XDocument? relsDoc = package.LoadPartXml(relsPath);
        List<string> calcChainParts = [];

        if (relsDoc?.Root is not null)
        {
            XNamespace pkgRelNs = OpenXmlNamespaces.PackageRelationships;
            List<XElement> calcRels = relsDoc.Root
                .Elements(pkgRelNs + "Relationship")
                .Where(r => OpenXmlNamespaces.IsOfficeRelationshipType(r.Attribute("Type")?.Value, "calcChain"))
                .ToList();

            foreach (XElement rel in calcRels)
            {
                string? target = rel.Attribute("Target")?.Value;
                if (!string.IsNullOrEmpty(target))
                {
                    calcChainParts.Add(XlsxPackage.ResolveRelativePath(relsPath, target));
                }

                rel.Remove();
            }

            if (calcRels.Count > 0)
            {
                package.SetPartXml(relsPath, relsDoc);
            }
        }

        if (calcChainParts.Count == 0 && package.HasPart("xl/calcChain.xml"))
        {
            calcChainParts.Add("xl/calcChain.xml");
        }

        if (calcChainParts.Count == 0)
        {
            return;
        }

        XDocument? ctDoc = package.LoadPartXml("[Content_Types].xml");
        bool ctModified = false;

        foreach (string part in calcChainParts)
        {
            _ = package.RemovePart(part);

            if (ctDoc?.Root is not null)
            {
                XNamespace ctNs = OpenXmlNamespaces.ContentTypes;
                string overridePartName = string.Concat("/", XlsxPackage.NormalizePartPath(part));
                List<XElement> overrides = ctDoc.Root
                    .Elements(ctNs + "Override")
                    .Where(el => string.Equals(el.Attribute("PartName")?.Value, overridePartName, StringComparison.OrdinalIgnoreCase))
                    .ToList();

                foreach (XElement ov in overrides)
                {
                    ov.Remove();
                    ctModified = true;
                }
            }
        }

        if (ctModified && ctDoc is not null)
        {
            package.SetPartXml("[Content_Types].xml", ctDoc);
        }
    }

    private static XElement GetOrCreateRow(XElement sheetData, int targetRow, XNamespace ns)
    {
        XName rowName = ns + "row";
        XElement? insertBefore = null;

        foreach (XElement existingRow in sheetData.Elements(rowName))
        {
            string? rAttr = existingRow.Attribute("r")?.Value;
            if (int.TryParse(rAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int r))
            {
                if (r == targetRow)
                {
                    return existingRow;
                }

                if (r > targetRow)
                {
                    insertBefore = existingRow;
                    break;
                }
            }
        }

        XElement newRow = new(rowName, new XAttribute("r", targetRow.ToString(CultureInfo.InvariantCulture)));
        if (insertBefore is not null)
        {
            insertBefore.AddBeforeSelf(newRow);
        }
        else
        {
            sheetData.Add(newRow);
        }

        return newRow;
    }

    private static void WriteOaDateCell(
        XElement cellElement,
        DateTime dtVal,
        XNamespace ns,
        SharedStringTable sharedStrings,
        StyleSheetInfo styles,
        XDocument? stylesDoc,
        Dictionary<int, int> derivedDateStyles,
        ref bool stylesModified,
        CultureInfo formatCulture)
    {
        // Excel OADate requires year >= 100 (and dates >= 1900-01-01 display cleanly without ### in Excel)
        if (dtVal.Year < 1900)
        {
            int idx = sharedStrings.GetOrAddPlainString(dtVal.ToString("yyyy-MM-dd", formatCulture));
            cellElement.SetAttributeValue("t", "s");
            cellElement.Add(new XElement(ns + "v", idx.ToString(CultureInfo.InvariantCulture)));
            return;
        }

        string? sAttr = cellElement.Attribute("s")?.Value;
        int currentStyle = int.TryParse(sAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedStyle)
            ? parsedStyle
            : 0;

        // If the cell does not already carry a Date format, clone its existing <xf> (preserving border, fill, font, alignment)
        // and attach built-in Short Date (numFmtId=14) so Excel renders a formatted date rather than a raw serial integer.
        if (!styles.IsDateStyle(currentStyle) && stylesDoc?.Root is not null)
        {
            if (!derivedDateStyles.TryGetValue(currentStyle, out int derivedIdx))
            {
                int? created = GetOrCreateDerivedDateCellXf(stylesDoc, currentStyle, out bool addedNewXf);
                if (created.HasValue)
                {
                    derivedIdx = created.Value;
                    derivedDateStyles[currentStyle] = derivedIdx;
                    if (addedNewXf)
                    {
                        stylesModified = true;
                    }
                }
                else
                {
                    derivedIdx = currentStyle;
                }
            }

            cellElement.SetAttributeValue("s", derivedIdx.ToString(CultureInfo.InvariantCulture));
        }

        double serial = dtVal.ToOADate();
        cellElement.Add(new XElement(ns + "v", serial.ToString("G17", CultureInfo.InvariantCulture)));
    }

    private static int? GetOrCreateDerivedDateCellXf(XDocument stylesDoc, int sourceStyleIndex, out bool addedNewXf)
    {
        addedNewXf = false;
        XElement? root = stylesDoc.Root;
        if (root is null)
        {
            return null;
        }

        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(root);
        XElement? cellXfs = root.Element(ns + "cellXfs");
        if (cellXfs is null)
        {
            return null;
        }

        List<XElement> xfs = cellXfs.Elements(ns + "xf").ToList();
        if (sourceStyleIndex == 0)
        {
            for (int i = 0; i < xfs.Count; i++)
            {
                XElement candidate = xfs[i];
                if (string.Equals(candidate.Attribute("numFmtId")?.Value, "14", StringComparison.Ordinal) &&
                    string.Equals(candidate.Attribute("fontId")?.Value ?? "0", "0", StringComparison.Ordinal) &&
                    string.Equals(candidate.Attribute("fillId")?.Value ?? "0", "0", StringComparison.Ordinal) &&
                    string.Equals(candidate.Attribute("borderId")?.Value ?? "0", "0", StringComparison.Ordinal))
                {
                    return i;
                }
            }
        }

        XElement clonedXf;
        if (sourceStyleIndex >= 0 && sourceStyleIndex < xfs.Count)
        {
            clonedXf = new XElement(xfs[sourceStyleIndex]);
            clonedXf.SetAttributeValue("numFmtId", "14");
            clonedXf.SetAttributeValue("applyNumberFormat", "1");
        }
        else
        {
            clonedXf = new XElement(
                ns + "xf",
                new XAttribute("numFmtId", "14"),
                new XAttribute("fontId", "0"),
                new XAttribute("fillId", "0"),
                new XAttribute("borderId", "0"),
                new XAttribute("xfId", "0"),
                new XAttribute("applyNumberFormat", "1"));
        }

        int newIndex = xfs.Count;
        cellXfs.Add(clonedXf);
        cellXfs.SetAttributeValue("count", (newIndex + 1).ToString(CultureInfo.InvariantCulture));
        addedNewXf = true;
        return newIndex;
    }
}
