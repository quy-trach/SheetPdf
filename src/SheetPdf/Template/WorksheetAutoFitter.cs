using System.Globalization;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Template;

/// <summary>
/// Computes accurate Excel column widths (<c>AutoFitColumns</c>) and row heights (<c>AutoFitRows</c>)
/// across both template XML cells and <see cref="WorksheetPatchBuffer"/> cells while respecting
/// inherited template styles, merged cells, number formats, CJK wide glyphs, bold scaling, and multi-line/wrapped text.
/// </summary>
internal static class WorksheetAutoFitter
{
    public static void AutoFitColumns(
        XDocument sheetDoc,
        WorksheetPatchBuffer patchBuffer,
        SharedStringTable sharedStrings,
        DynamicStyleComposer styleComposer,
        double minWidth,
        double maxWidth)
    {
        XElement? root = sheetDoc.Root;
        if (root is null)
        {
            return;
        }

        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(root);
        MergeRowIndex horizontalMerges = LoadMergeRowIndex(root, ns, horizontalOnly: true);

        double[] colMaxWidths = new double[64];
        bool[] colHasContent = new bool[64];
        int highestCol = 0;

        void RecordWidth(int col, double width)
        {
            if (col < 1 || width <= 0)
            {
                return;
            }

            if (col >= colMaxWidths.Length)
            {
                int newLen = Math.Max(col + 1, colMaxWidths.Length * 2);
                Array.Resize(ref colMaxWidths, newLen);
                Array.Resize(ref colHasContent, newLen);
            }

            colHasContent[col] = true;
            if (width > colMaxWidths[col])
            {
                colMaxWidths[col] = width;
            }

            if (col > highestCol)
            {
                highestCol = col;
            }
        }

        XName cName = ns + "c";
        XName vName = ns + "v";
        XName isName = ns + "is";
        List<(int RowNum, XElement Element)> xmlRows = LoadSortedXmlRows(root.Element(ns + "sheetData"), ns);
        int maxPatchRow = patchBuffer.HasAnyCellPatches ? patchBuffer.MaxActiveRow : 0;

        int xmlIdx = 0;
        int patchRowNum = 1;

        while (xmlIdx < xmlRows.Count || patchRowNum <= maxPatchRow)
        {
            RowPatchBuffer? patchRow = null;
            while (patchRowNum <= maxPatchRow)
            {
                patchRow = patchBuffer.GetRowOrNull(patchRowNum);
                if (patchRow is not null && patchRow.Count > 0)
                {
                    break;
                }

                patchRowNum++;
            }

            bool hasXml = xmlIdx < xmlRows.Count;
            bool hasPatch = patchRowNum <= maxPatchRow && patchRow is not null;
            if (!hasXml && !hasPatch)
            {
                break;
            }

            int xmlRowNum = hasXml ? xmlRows[xmlIdx].RowNum : int.MaxValue;
            int activePatchNum = hasPatch ? patchRowNum : int.MaxValue;

            if (xmlRowNum < activePatchNum)
            {
                bool checkMerges = horizontalMerges.HasAny && horizontalMerges.RowHasMerges(xmlRowNum);
                int fallbackCol = 1;
                foreach (XElement cellEl in xmlRows[xmlIdx].Element.Elements(cName))
                {
                    int colNum = ParseCellColumn(cellEl, fallbackCol);
                    fallbackCol = colNum + 1;
                    if (checkMerges && horizontalMerges.Contains(xmlRowNum, colNum))
                    {
                        continue;
                    }

                    int baseStyleIdx = ParseStyleIndex(cellEl);
                    RecordWidth(colNum, EstimateXmlCellWidth(cellEl, vName, isName, baseStyleIdx, sharedStrings, styleComposer));
                }

                xmlIdx++;
            }
            else if (activePatchNum < xmlRowNum)
            {
                bool checkMerges = horizontalMerges.HasAny && horizontalMerges.RowHasMerges(activePatchNum);
                ReadOnlySpan<CellPatch> patches = patchRow!.Cells;
                for (int i = 0; i < patches.Length; i++)
                {
                    ref readonly CellPatch patch = ref patches[i];
                    if (patch.Kind is CellPatchKind.StyleOnly or CellPatchKind.Blank)
                    {
                        continue;
                    }

                    if (checkMerges && horizontalMerges.Contains(activePatchNum, patch.Column))
                    {
                        continue;
                    }

                    int styleIdx = ResolvePatchedStyleIndex(baseStyleIdx: 0, in patch, styleComposer);
                    RecordWidth(patch.Column, EstimatePatchedCellWidth(in patch, styleIdx, sharedStrings, styleComposer));
                }

                patchRowNum++;
            }
            else
            {
                bool checkMerges = horizontalMerges.HasAny && horizontalMerges.RowHasMerges(xmlRowNum);
                List<(int Col, XElement El)> xmlCells = LoadSortedXmlCells(xmlRows[xmlIdx].Element, cName);
                ReadOnlySpan<CellPatch> patches = patchRow!.Cells;
                int xIdx = 0;
                int pIdx = 0;

                while (xIdx < xmlCells.Count || pIdx < patches.Length)
                {
                    int xCol = xIdx < xmlCells.Count ? xmlCells[xIdx].Col : int.MaxValue;
                    int pCol = pIdx < patches.Length ? patches[pIdx].Column : int.MaxValue;

                    if (xCol < pCol)
                    {
                        if (!checkMerges || !horizontalMerges.Contains(xmlRowNum, xCol))
                        {
                            XElement cellEl = xmlCells[xIdx].El;
                            int baseStyleIdx = ParseStyleIndex(cellEl);
                            RecordWidth(xCol, EstimateXmlCellWidth(cellEl, vName, isName, baseStyleIdx, sharedStrings, styleComposer));
                        }

                        xIdx++;
                    }
                    else if (pCol < xCol)
                    {
                        ref readonly CellPatch patch = ref patches[pIdx];
                        if (patch.Kind is not (CellPatchKind.StyleOnly or CellPatchKind.Blank) &&
                            (!checkMerges || !horizontalMerges.Contains(xmlRowNum, pCol)))
                        {
                            int styleIdx = ResolvePatchedStyleIndex(baseStyleIdx: 0, in patch, styleComposer);
                            RecordWidth(pCol, EstimatePatchedCellWidth(in patch, styleIdx, sharedStrings, styleComposer));
                        }

                        pIdx++;
                    }
                    else
                    {
                        if (!checkMerges || !horizontalMerges.Contains(xmlRowNum, xCol))
                        {
                            XElement cellEl = xmlCells[xIdx].El;
                            ref readonly CellPatch patch = ref patches[pIdx];
                            int baseStyleIdx = ParseStyleIndex(cellEl);
                            int mergedStyleIdx = ResolvePatchedStyleIndex(baseStyleIdx, in patch, styleComposer);

                            if (patch.Kind == CellPatchKind.StyleOnly)
                            {
                                RecordWidth(xCol, EstimateXmlCellWidth(cellEl, vName, isName, mergedStyleIdx, sharedStrings, styleComposer));
                            }
                            else if (patch.Kind != CellPatchKind.Blank)
                            {
                                RecordWidth(xCol, EstimatePatchedCellWidth(in patch, mergedStyleIdx, sharedStrings, styleComposer));
                            }
                        }

                        xIdx++;
                        pIdx++;
                    }
                }

                xmlIdx++;
                patchRowNum++;
            }
        }

        for (int c = 1; c <= highestCol; c++)
        {
            if (!colHasContent[c])
            {
                continue;
            }

            double clamped = Math.Round(Math.Clamp(colMaxWidths[c], minWidth, maxWidth), 2);
            patchBuffer.SetColumnWidth(c, clamped);
        }
    }

    public static void AutoFitRows(
        XDocument sheetDoc,
        WorksheetPatchBuffer patchBuffer,
        SharedStringTable sharedStrings,
        DynamicStyleComposer styleComposer,
        double minHeight,
        double maxHeight,
        bool shrinkToFit)
    {
        XElement? root = sheetDoc.Root;
        if (root is null)
        {
            return;
        }

        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(root);
        MergeRowIndex verticalMerges = LoadMergeRowIndex(root, ns, horizontalOnly: false);
        EffectiveColumnWidthLookup colWidths = BuildEffectiveColumnWidths(root, ns, patchBuffer);

        Dictionary<int, double> rowExistingHeights = [];
        Dictionary<int, double> rowNeededHeights = [];

        void RecordHeight(int row, double needed)
        {
            if (needed <= 0)
            {
                return;
            }

            if (!rowNeededHeights.TryGetValue(row, out double prev) || needed > prev)
            {
                rowNeededHeights[row] = needed;
            }
        }

        XName cName = ns + "c";
        XName vName = ns + "v";
        XName isName = ns + "is";
        List<(int RowNum, XElement Element)> xmlRows = LoadSortedXmlRows(root.Element(ns + "sheetData"), ns);
        int maxPatchRow = patchBuffer.MaxActiveRow;

        int xmlIdx = 0;
        int patchRowNum = 1;

        while (xmlIdx < xmlRows.Count || patchRowNum <= maxPatchRow)
        {
            RowPatchBuffer? patchRow = null;
            while (patchRowNum <= maxPatchRow)
            {
                patchRow = patchBuffer.GetRowOrNull(patchRowNum);
                if (patchRow is not null && (patchRow.Count > 0 || patchRow.ExplicitHeight.HasValue))
                {
                    break;
                }

                patchRowNum++;
            }

            bool hasXml = xmlIdx < xmlRows.Count;
            bool hasPatch = patchRowNum <= maxPatchRow && patchRow is not null;
            if (!hasXml && !hasPatch)
            {
                break;
            }

            int xmlRowNum = hasXml ? xmlRows[xmlIdx].RowNum : int.MaxValue;
            int activePatchNum = hasPatch ? patchRowNum : int.MaxValue;

            if (xmlRowNum < activePatchNum)
            {
                XElement rowEl = xmlRows[xmlIdx].Element;
                RecordXmlRowHeightIfPresent(rowEl, xmlRowNum, rowExistingHeights);

                bool checkMerges = verticalMerges.HasAny && verticalMerges.RowHasMerges(xmlRowNum);
                int fallbackCol = 1;
                foreach (XElement cellEl in rowEl.Elements(cName))
                {
                    int colNum = ParseCellColumn(cellEl, fallbackCol);
                    fallbackCol = colNum + 1;
                    if (checkMerges && verticalMerges.Contains(xmlRowNum, colNum))
                    {
                        continue;
                    }

                    string? text = ReadXmlCellText(cellEl, vName, isName, sharedStrings);
                    if (!string.IsNullOrEmpty(text))
                    {
                        StyleMetrics m = styleComposer.GetStyleMetrics(ParseStyleIndex(cellEl));
                        RecordHeight(xmlRowNum, EstimateTextRowHeight(text, m, colWidths.GetWidth(colNum)));
                    }
                }

                xmlIdx++;
            }
            else if (activePatchNum < xmlRowNum)
            {
                if (patchRow!.ExplicitHeight.HasValue)
                {
                    rowExistingHeights[activePatchNum] = patchRow.ExplicitHeight.Value;
                }

                bool checkMerges = verticalMerges.HasAny && verticalMerges.RowHasMerges(activePatchNum);
                ReadOnlySpan<CellPatch> patches = patchRow.Cells;
                for (int i = 0; i < patches.Length; i++)
                {
                    ref readonly CellPatch patch = ref patches[i];
                    if (patch.Kind != CellPatchKind.SharedString)
                    {
                        continue;
                    }

                    if (checkMerges && verticalMerges.Contains(activePatchNum, patch.Column))
                    {
                        continue;
                    }

                    string text = sharedStrings.GetTextOrEmpty((int)patch.Int64OrSstValue);
                    if (string.IsNullOrEmpty(text))
                    {
                        continue;
                    }

                    int styleIdx = ResolvePatchedStyleIndex(baseStyleIdx: 0, in patch, styleComposer);
                    StyleMetrics m = styleComposer.GetStyleMetrics(styleIdx);
                    RecordHeight(activePatchNum, EstimateTextRowHeight(text, m, colWidths.GetWidth(patch.Column)));
                }

                patchRowNum++;
            }
            else
            {
                XElement rowEl = xmlRows[xmlIdx].Element;
                RecordXmlRowHeightIfPresent(rowEl, xmlRowNum, rowExistingHeights);
                if (patchRow!.ExplicitHeight.HasValue)
                {
                    rowExistingHeights[xmlRowNum] = patchRow.ExplicitHeight.Value;
                }

                bool checkMerges = verticalMerges.HasAny && verticalMerges.RowHasMerges(xmlRowNum);
                List<(int Col, XElement El)> xmlCells = LoadSortedXmlCells(rowEl, cName);
                ReadOnlySpan<CellPatch> patches = patchRow.Cells;
                int xIdx = 0;
                int pIdx = 0;

                while (xIdx < xmlCells.Count || pIdx < patches.Length)
                {
                    int xCol = xIdx < xmlCells.Count ? xmlCells[xIdx].Col : int.MaxValue;
                    int pCol = pIdx < patches.Length ? patches[pIdx].Column : int.MaxValue;

                    if (xCol < pCol)
                    {
                        if (!checkMerges || !verticalMerges.Contains(xmlRowNum, xCol))
                        {
                            XElement cellEl = xmlCells[xIdx].El;
                            string? text = ReadXmlCellText(cellEl, vName, isName, sharedStrings);
                            if (!string.IsNullOrEmpty(text))
                            {
                                StyleMetrics m = styleComposer.GetStyleMetrics(ParseStyleIndex(cellEl));
                                RecordHeight(xmlRowNum, EstimateTextRowHeight(text, m, colWidths.GetWidth(xCol)));
                            }
                        }

                        xIdx++;
                    }
                    else if (pCol < xCol)
                    {
                        ref readonly CellPatch patch = ref patches[pIdx];
                        if (patch.Kind == CellPatchKind.SharedString &&
                            (!checkMerges || !verticalMerges.Contains(xmlRowNum, pCol)))
                        {
                            string text = sharedStrings.GetTextOrEmpty((int)patch.Int64OrSstValue);
                            if (!string.IsNullOrEmpty(text))
                            {
                                int styleIdx = ResolvePatchedStyleIndex(baseStyleIdx: 0, in patch, styleComposer);
                                StyleMetrics m = styleComposer.GetStyleMetrics(styleIdx);
                                RecordHeight(xmlRowNum, EstimateTextRowHeight(text, m, colWidths.GetWidth(pCol)));
                            }
                        }

                        pIdx++;
                    }
                    else
                    {
                        if (!checkMerges || !verticalMerges.Contains(xmlRowNum, xCol))
                        {
                            XElement cellEl = xmlCells[xIdx].El;
                            ref readonly CellPatch patch = ref patches[pIdx];
                            int baseStyleIdx = ParseStyleIndex(cellEl);
                            int mergedStyleIdx = ResolvePatchedStyleIndex(baseStyleIdx, in patch, styleComposer);

                            string? text = patch.Kind switch
                            {
                                CellPatchKind.StyleOnly => ReadXmlCellText(cellEl, vName, isName, sharedStrings),
                                CellPatchKind.SharedString => sharedStrings.GetTextOrEmpty((int)patch.Int64OrSstValue),
                                _ => null
                            };

                            if (!string.IsNullOrEmpty(text))
                            {
                                StyleMetrics m = styleComposer.GetStyleMetrics(mergedStyleIdx);
                                RecordHeight(xmlRowNum, EstimateTextRowHeight(text, m, colWidths.GetWidth(xCol)));
                            }
                        }

                        xIdx++;
                        pIdx++;
                    }
                }

                xmlIdx++;
                patchRowNum++;
            }
        }

        foreach (KeyValuePair<int, double> kvp in rowNeededHeights)
        {
            int row = kvp.Key;
            double clamped = Math.Round(Math.Clamp(kvp.Value, minHeight, maxHeight), 2);
            if (!shrinkToFit && rowExistingHeights.TryGetValue(row, out double existing) && existing >= clamped)
            {
                continue;
            }

            // Avoid mutating single-line rows that already fit standard default height unless shrinkToFit is requested
            if (!shrinkToFit && !rowExistingHeights.ContainsKey(row) && clamped <= minHeight + 0.5)
            {
                continue;
            }

            patchBuffer.SetRowHeight(row, clamped);
        }
    }

    private static int ResolvePatchedStyleIndex(int baseStyleIdx, in CellPatch patch, DynamicStyleComposer styleComposer)
    {
        if (patch.Style is null)
        {
            return baseStyleIdx;
        }

        if (baseStyleIdx == 0 && patch.ResolvedBase0Style >= 0)
        {
            return patch.ResolvedBase0Style;
        }

        return styleComposer.ResolveStyle(baseStyleIdx, patch.Style);
    }

    private static List<(int RowNum, XElement Element)> LoadSortedXmlRows(XElement? sheetData, XNamespace ns)
    {
        List<(int RowNum, XElement Element)> rows = [];
        if (sheetData is null)
        {
            return rows;
        }

        XName rowName = ns + "row";
        int fallbackRow = 1;
        int prevRow = 0;
        bool sorted = true;

        foreach (XElement rowEl in sheetData.Elements(rowName))
        {
            int r = ParseRowNumber(rowEl, fallbackRow);
            fallbackRow = r + 1;
            if (r < prevRow)
            {
                sorted = false;
            }

            prevRow = r;
            rows.Add((r, rowEl));
        }

        if (!sorted)
        {
            rows.Sort(static (a, b) => a.RowNum.CompareTo(b.RowNum));
        }

        return rows;
    }

    private static List<(int Col, XElement El)> LoadSortedXmlCells(XElement rowEl, XName cName)
    {
        List<(int Col, XElement El)> cells = [];
        int fallbackCol = 1;
        int prevCol = 0;
        bool sorted = true;

        foreach (XElement cellEl in rowEl.Elements(cName))
        {
            int c = ParseCellColumn(cellEl, fallbackCol);
            fallbackCol = c + 1;
            if (c < prevCol)
            {
                sorted = false;
            }

            prevCol = c;
            cells.Add((c, cellEl));
        }

        if (!sorted)
        {
            cells.Sort(static (a, b) => a.Col.CompareTo(b.Col));
        }

        return cells;
    }

    private static void RecordXmlRowHeightIfPresent(XElement rowEl, int rowNum, Dictionary<int, double> rowExistingHeights)
    {
        string? htAttr = rowEl.Attribute("ht")?.Value;
        if (!string.IsNullOrEmpty(htAttr) &&
            double.TryParse(htAttr, NumberStyles.Float, CultureInfo.InvariantCulture, out double existingHt) &&
            existingHt > 0)
        {
            rowExistingHeights[rowNum] = existingHt;
        }
    }

    private static double EstimateXmlCellWidth(
        XElement cellEl,
        XName vName,
        XName isName,
        int styleIndex,
        SharedStringTable sharedStrings,
        DynamicStyleComposer styleComposer)
    {
        string? typeAttr = cellEl.Attribute("t")?.Value;
        StyleMetrics metrics = styleComposer.GetStyleMetrics(styleIndex);

        if (string.Equals(typeAttr, "s", StringComparison.Ordinal))
        {
            string? rawIdx = cellEl.Element(vName)?.Value;
            if (int.TryParse(rawIdx, NumberStyles.Integer, CultureInfo.InvariantCulture, out int sstIdx))
            {
                return EstimateStringWidth(sharedStrings.GetTextOrEmpty(sstIdx), metrics);
            }

            return 0;
        }

        if (string.Equals(typeAttr, "inlineStr", StringComparison.Ordinal))
        {
            XElement? isEl = cellEl.Element(isName);
            if (isEl is not null)
            {
                return EstimateStringWidth(SharedStringItem.ParseElement(isEl).LogicalText, metrics);
            }

            return 0;
        }

        if (string.Equals(typeAttr, "str", StringComparison.Ordinal))
        {
            string? strVal = cellEl.Element(vName)?.Value;
            return !string.IsNullOrEmpty(strVal) ? EstimateStringWidth(strVal, metrics) : 0;
        }

        if (string.Equals(typeAttr, "b", StringComparison.Ordinal))
        {
            return 8.0;
        }

        string? vText = cellEl.Element(vName)?.Value;
        if (string.IsNullOrEmpty(vText))
        {
            return 0;
        }

        if (metrics.IsDateFormat)
        {
            return EstimateDateWidth(metrics);
        }

        if (double.TryParse(vText, NumberStyles.Float, CultureInfo.InvariantCulture, out double dbl))
        {
            return EstimateNumericWidth(dbl, vText.Length, metrics);
        }

        return EstimateStringWidth(vText, metrics);
    }

    private static double EstimatePatchedCellWidth(
        in CellPatch patch,
        int styleIndex,
        SharedStringTable sharedStrings,
        DynamicStyleComposer styleComposer)
    {
        StyleMetrics metrics = styleComposer.GetStyleMetrics(styleIndex);
        switch (patch.Kind)
        {
            case CellPatchKind.SharedString:
                return EstimateStringWidth(sharedStrings.GetTextOrEmpty((int)patch.Int64OrSstValue), metrics);

            case CellPatchKind.Boolean:
                return 8.0;

            case CellPatchKind.OaDate:
                return EstimateDateWidth(metrics);

            case CellPatchKind.Int64:
                return EstimateNumericWidth(patch.Int64OrSstValue, CountInt64Chars(patch.Int64OrSstValue), metrics);

            case CellPatchKind.Decimal:
            {
                Span<char> buf = stackalloc char[40];
                int rawLen = patch.DecimalValue.TryFormat(buf, out int written, default, CultureInfo.InvariantCulture)
                    ? written
                    : 12;
                return EstimateNumericWidth((double)patch.DecimalValue, rawLen, metrics);
            }

            case CellPatchKind.Double:
            {
                Span<char> buf = stackalloc char[32];
                int rawLen = patch.DoubleValue.TryFormat(buf, out int written, "G15", CultureInfo.InvariantCulture)
                    ? written
                    : 12;
                return EstimateNumericWidth(patch.DoubleValue, rawLen, metrics);
            }

            default:
                return 0;
        }
    }

    private static double EstimateStringWidth(string text, StyleMetrics metrics)
    {
        if (string.IsNullOrEmpty(text))
        {
            return 0;
        }

        double maxLine = 0;
        double currentLine = 0;
        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];
            if (ch == '\r')
            {
                continue;
            }

            if (ch == '\n')
            {
                if (metrics.WrapText)
                {
                    if (currentLine > maxLine)
                    {
                        maxLine = currentLine;
                    }

                    currentLine = 0;
                }

                continue;
            }

            currentLine += MeasureCharWidth(ch);
        }

        if (currentLine > maxLine)
        {
            maxLine = currentLine;
        }

        double scale = (metrics.FontSize / 11.0) * (metrics.Bold ? 1.08 : 1.0);
        return (maxLine * scale) + 3.2;
    }

    private static double EstimateNumericWidth(double value, int rawCharLength, StyleMetrics metrics)
    {
        int decimalPlaces = ResolveFixedDecimalPlaces(metrics.NumFmtId, metrics.CustomNumFmtCode, out bool hasThousands, out int literalChars);
        double charCount;
        if (decimalPlaces >= 0)
        {
            double absInt = Math.Floor(Math.Abs(value));
            int intDigits = absInt < 1.0 ? 1 : (int)Math.Floor(Math.Log10(absInt)) + 1;
            int commas = hasThousands ? Math.Max(0, (intDigits - 1) / 3) : 0;
            int sign = value < 0 ? 1 : 0;
            int dotAndFrac = decimalPlaces > 0 ? 1 + decimalPlaces : 0;
            charCount = sign + intDigits + commas + dotAndFrac + literalChars;
        }
        else
        {
            charCount = rawCharLength;
        }

        double scale = (metrics.FontSize / 11.0) * (metrics.Bold ? 1.08 : 1.0);
        return (charCount * 1.05 * scale) + 3.2;
    }

    private static double EstimateDateWidth(StyleMetrics metrics)
    {
        double baseChars = 11.0;
        if (!string.IsNullOrEmpty(metrics.CustomNumFmtCode))
        {
            int semi = metrics.CustomNumFmtCode.IndexOf(';', StringComparison.Ordinal);
            string positive = semi >= 0 ? metrics.CustomNumFmtCode[..semi] : metrics.CustomNumFmtCode;
            baseChars = Math.Clamp(positive.Length, 8, 24);
        }
        else if (metrics.NumFmtId == 22)
        {
            baseChars = 17.0;
        }

        double scale = (metrics.FontSize / 11.0) * (metrics.Bold ? 1.08 : 1.0);
        return (baseChars * scale) + 3.2;
    }

    private static int ResolveFixedDecimalPlaces(int numFmtId, string? customCode, out bool hasThousands, out int extraLiteralChars)
    {
        hasThousands = false;
        extraLiteralChars = 0;

        switch (numFmtId)
        {
            case 1:
                return 0;
            case 2:
                return 2;
            case 3:
                hasThousands = true;
                return 0;
            case 4:
                hasThousands = true;
                return 2;
            case 9:
                extraLiteralChars = 1;
                return 0;
            case 10:
                extraLiteralChars = 1;
                return 2;
        }

        if (string.IsNullOrWhiteSpace(customCode))
        {
            return -1;
        }

        int semi = customCode.IndexOf(';', StringComparison.Ordinal);
        ReadOnlySpan<char> section = semi >= 0 ? customCode.AsSpan(0, semi) : customCode.AsSpan();
        bool inQuotes = false;
        bool inBrackets = false;
        bool afterDot = false;
        int decimals = 0;
        bool sawNumberPlaceholder = false;

        for (int i = 0; i < section.Length; i++)
        {
            char ch = section[i];
            if (inQuotes)
            {
                if (ch == '"')
                {
                    inQuotes = false;
                }
                else
                {
                    extraLiteralChars++;
                }

                continue;
            }

            if (inBrackets)
            {
                if (ch == ']')
                {
                    inBrackets = false;
                }

                continue;
            }

            if (ch == '"')
            {
                inQuotes = true;
                continue;
            }

            if (ch == '[')
            {
                inBrackets = true;
                continue;
            }

            if (ch is '\\' or '_' or '*')
            {
                i++;
                continue;
            }

            if (ch == ',')
            {
                hasThousands = true;
                continue;
            }

            if (ch == '.')
            {
                afterDot = true;
                continue;
            }

            if (ch is '0' or '#' or '?')
            {
                sawNumberPlaceholder = true;
                if (afterDot)
                {
                    decimals++;
                }

                continue;
            }

            if (ch == '%')
            {
                extraLiteralChars++;
            }
        }

        return sawNumberPlaceholder ? decimals : -1;
    }

    private static double EstimateTextRowHeight(string text, StyleMetrics metrics, double columnWidth)
    {
        double scale = (metrics.FontSize / 11.0) * (metrics.Bold ? 1.06 : 1.0);
        double usableWidth = Math.Max(2.0, columnWidth - 2.2);
        int totalLines = 0;
        double currentLineWidth = 0;

        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];
            if (ch == '\r')
            {
                continue;
            }

            if (ch == '\n')
            {
                totalLines += metrics.WrapText
                    ? Math.Max(1, (int)Math.Ceiling((currentLineWidth * scale) / usableWidth))
                    : 1;
                currentLineWidth = 0;
                continue;
            }

            currentLineWidth += MeasureCharWidth(ch);
        }

        totalLines += metrics.WrapText
            ? Math.Max(1, (int)Math.Ceiling((currentLineWidth * scale) / usableWidth))
            : 1;

        if (totalLines < 1)
        {
            totalLines = 1;
        }

        double lineHeight = Math.Max(14.5, metrics.FontSize * 1.32);
        return (totalLines * lineHeight) + 4.0;
    }

    private static double MeasureCharWidth(char ch)
    {
        if (ch is (>= '\u1100' and <= '\u11FF')
            or (>= '\u2E80' and <= '\u9FFF')
            or (>= '\uAC00' and <= '\uD7AF')
            or (>= '\uF900' and <= '\uFAFF')
            or (>= '\uFE30' and <= '\uFE6F')
            or (>= '\uFF00' and <= '\uFF60'))
        {
            return 1.95;
        }

        // Fullwidth Roman numerals (Ⅰ, Ⅱ, Ⅲ, Ⅳ...) and wide symbols
        if (ch is (>= '\u2160' and <= '\u218F')
            or (>= '\u2460' and <= '\u24FF')
            or '\u2014' or '\u2015')
        {
            return 1.65;
        }

        if (ch is 'W' or 'M' or '@' or '%')
        {
            return 1.25;
        }

        if (ch is >= 'A' and <= 'Z')
        {
            return 1.12;
        }

        if (ch is 'i' or 'l' or 'I' or '!' or '.' or ',' or ':' or ';' or ' ')
        {
            return 0.6;
        }

        return 1.0;
    }

    private static int CountInt64Chars(long value)
    {
        if (value == 0)
        {
            return 1;
        }

        int len = value < 0 ? 1 : 0;
        ulong mag = value < 0 ? (ulong)(-(value + 1)) + 1UL : (ulong)value;
        while (mag > 0)
        {
            len++;
            mag /= 10;
        }

        return len;
    }

    private static string? ReadXmlCellText(XElement cellEl, XName vName, XName isName, SharedStringTable sharedStrings)
    {
        string? typeAttr = cellEl.Attribute("t")?.Value;
        if (string.Equals(typeAttr, "s", StringComparison.Ordinal))
        {
            string? rawIdx = cellEl.Element(vName)?.Value;
            if (int.TryParse(rawIdx, NumberStyles.Integer, CultureInfo.InvariantCulture, out int sstIdx))
            {
                return sharedStrings.GetTextOrEmpty(sstIdx);
            }

            return null;
        }

        if (string.Equals(typeAttr, "inlineStr", StringComparison.Ordinal))
        {
            XElement? isEl = cellEl.Element(isName);
            return isEl is not null ? SharedStringItem.ParseElement(isEl).LogicalText : null;
        }

        if (string.Equals(typeAttr, "str", StringComparison.Ordinal))
        {
            return cellEl.Element(vName)?.Value;
        }

        return null;
    }

    private static MergeRowIndex LoadMergeRowIndex(
        XElement worksheetRoot,
        XNamespace ns,
        bool horizontalOnly)
    {
        XElement? mergeCellsEl = worksheetRoot.Element(ns + "mergeCells");
        if (mergeCellsEl is null)
        {
            return MergeRowIndex.Empty;
        }

        Dictionary<int, List<(int StartCol, int EndCol)>>? byRow = null;
        foreach (XElement mc in mergeCellsEl.Elements(ns + "mergeCell"))
        {
            string? refAttr = mc.Attribute("ref")?.Value;
            if (string.IsNullOrEmpty(refAttr) || !CellRange.TryParse(refAttr, out CellRange range))
            {
                continue;
            }

            bool matches = horizontalOnly
                ? range.End.Column > range.Start.Column
                : range.End.Row > range.Start.Row;

            if (!matches)
            {
                continue;
            }

            byRow ??= [];
            for (int r = range.Start.Row; r <= range.End.Row; r++)
            {
                if (!byRow.TryGetValue(r, out List<(int StartCol, int EndCol)>? spans))
                {
                    spans = [];
                    byRow[r] = spans;
                }

                spans.Add((range.Start.Column, range.End.Column));
            }
        }

        return byRow is null ? MergeRowIndex.Empty : new MergeRowIndex(byRow);
    }

    private sealed class MergeRowIndex(Dictionary<int, List<(int StartCol, int EndCol)>>? byRow)
    {
        public static MergeRowIndex Empty { get; } = new(null);

        public bool HasAny => byRow is not null && byRow.Count > 0;

        public bool RowHasMerges(int row) => byRow is not null && byRow.ContainsKey(row);

        public bool Contains(int row, int col)
        {
            if (byRow is null || !byRow.TryGetValue(row, out List<(int StartCol, int EndCol)>? spans))
            {
                return false;
            }

            for (int i = 0; i < spans.Count; i++)
            {
                (int startCol, int endCol) = spans[i];
                if (col >= startCol && col <= endCol)
                {
                    return true;
                }
            }

            return false;
        }
    }

    private static EffectiveColumnWidthLookup BuildEffectiveColumnWidths(
        XElement worksheetRoot,
        XNamespace ns,
        WorksheetPatchBuffer patchBuffer)
    {
        List<(int Min, int Max, double Width)> xmlSpans = [];
        XElement? colsEl = worksheetRoot.Element(ns + "cols");
        if (colsEl is not null)
        {
            foreach (XElement colEl in colsEl.Elements(ns + "col"))
            {
                if (int.TryParse(colEl.Attribute("min")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int min) &&
                    int.TryParse(colEl.Attribute("max")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int max) &&
                    double.TryParse(colEl.Attribute("width")?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double w) &&
                    w > 0)
                {
                    xmlSpans.Add((min, max, w));
                }
            }
        }

        return new EffectiveColumnWidthLookup(xmlSpans, patchBuffer.ColumnWidths);
    }

    private static int ParseRowNumber(XElement rowEl, int fallback)
    {
        string? rAttr = rowEl.Attribute("r")?.Value;
        return !string.IsNullOrEmpty(rAttr) &&
               int.TryParse(rAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int r)
            ? r
            : fallback;
    }

    private static int ParseCellColumn(XElement cellEl, int fallback)
    {
        string? rAttr = cellEl.Attribute("r")?.Value;
        return !string.IsNullOrEmpty(rAttr) && CellAddress.TryParse(rAttr, out CellAddress addr)
            ? addr.Column
            : fallback;
    }

    private static int ParseStyleIndex(XElement cellEl)
    {
        string? sAttr = cellEl.Attribute("s")?.Value;
        return !string.IsNullOrEmpty(sAttr) &&
               int.TryParse(sAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int s)
            ? s
            : 0;
    }

    private sealed class EffectiveColumnWidthLookup
    {
        private readonly List<(int Min, int Max, double Width)> _xmlSpans;
        private readonly Dictionary<int, double> _overrides;

        public EffectiveColumnWidthLookup(
            List<(int Min, int Max, double Width)> xmlSpans,
            Dictionary<int, double> overrides)
        {
            _xmlSpans = xmlSpans;
            _overrides = overrides;
        }

        public double GetWidth(int column)
        {
            if (_overrides.TryGetValue(column, out double overridden) && overridden > 0)
            {
                return overridden;
            }

            // Last matching span wins, matching OOXML reader semantics across all 1..16384 columns
            for (int i = _xmlSpans.Count - 1; i >= 0; i--)
            {
                (int min, int max, double w) = _xmlSpans[i];
                if (column >= min && column <= max)
                {
                    return w;
                }
            }

            return 8.43;
        }
    }
}
