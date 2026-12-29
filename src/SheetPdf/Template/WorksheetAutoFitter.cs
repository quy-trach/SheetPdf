using System.Globalization;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Template;

/// <summary>
/// Computes accurate Excel column widths (<c>AutoFitColumns</c>) and row heights (<c>AutoFitRows</c>)
/// across both template XML cells and <see cref="WorksheetPatchBuffer"/> cells while respecting
/// merged cells, number formats, CJK wide glyphs, bold scaling, and multi-line/wrapped text.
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
        List<CellRange> horizontalMerges = LoadMergeRanges(root, ns, horizontalOnly: true, out int minMergeRow, out int maxMergeRow);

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

        // 1. Scan template XML rows, deferring to patched cells when overridden at the same (row, col)
        XElement? sheetData = root.Element(ns + "sheetData");
        if (sheetData is not null)
        {
            XName rowName = ns + "row";
            XName cName = ns + "c";
            XName vName = ns + "v";
            XName isName = ns + "is";
            int fallbackRow = 1;

            foreach (XElement rowEl in sheetData.Elements(rowName))
            {
                int rowNum = ParseRowNumber(rowEl, fallbackRow);
                fallbackRow = rowNum + 1;
                RowPatchBuffer? patchRow = patchBuffer.GetRowOrNull(rowNum);
                bool checkMerges = horizontalMerges.Count > 0 && rowNum >= minMergeRow && rowNum <= maxMergeRow;

                int fallbackCol = 1;
                foreach (XElement cellEl in rowEl.Elements(cName))
                {
                    int colNum = ParseCellColumn(cellEl, fallbackCol);
                    fallbackCol = colNum + 1;

                    if (checkMerges && IsInRanges(horizontalMerges, rowNum, colNum))
                    {
                        continue;
                    }

                    int baseStyleIdx = ParseStyleIndex(cellEl);
                    if (patchRow is not null && patchRow.TryGetCell(colNum, out CellPatch patch))
                    {
                        if (patch.Kind != CellPatchKind.StyleOnly)
                        {
                            // Patched value will be measured in step 2 (with merged style resolved cleanly)
                            continue;
                        }

                        int mergedStyleIdx = patch.Style is not null
                            ? styleComposer.ResolveStyle(baseStyleIdx, patch.Style)
                            : baseStyleIdx;
                        double w = EstimateXmlCellWidth(cellEl, vName, isName, mergedStyleIdx, sharedStrings, styleComposer);
                        RecordWidth(colNum, w);
                        continue;
                    }

                    double xmlW = EstimateXmlCellWidth(cellEl, vName, isName, baseStyleIdx, sharedStrings, styleComposer);
                    RecordWidth(colNum, xmlW);
                }
            }
        }

        // 2. Scan all patched value cells directly from WorksheetPatchBuffer
        if (patchBuffer.HasAnyCellPatches)
        {
            int maxRow = patchBuffer.MaxActiveRow;
            for (int r = 1; r <= maxRow; r++)
            {
                RowPatchBuffer? rowBuf = patchBuffer.GetRowOrNull(r);
                if (rowBuf is null || rowBuf.Count == 0)
                {
                    continue;
                }

                bool checkMerges = horizontalMerges.Count > 0 && r >= minMergeRow && r <= maxMergeRow;
                ReadOnlySpan<CellPatch> cells = rowBuf.Cells;
                for (int i = 0; i < cells.Length; i++)
                {
                    ref readonly CellPatch patch = ref cells[i];
                    if (patch.Kind is CellPatchKind.StyleOnly or CellPatchKind.Blank)
                    {
                        continue;
                    }

                    if (checkMerges && IsInRanges(horizontalMerges, r, patch.Column))
                    {
                        continue;
                    }

                    int styleIdx = patch.ResolvedBase0Style >= 0
                        ? patch.ResolvedBase0Style
                        : (patch.Style is not null ? styleComposer.ResolveStyle(0, patch.Style) : 0);

                    double width = EstimatePatchedCellWidth(in patch, styleIdx, sharedStrings, styleComposer);
                    RecordWidth(patch.Column, width);
                }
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
        List<CellRange> verticalMerges = LoadMergeRanges(root, ns, horizontalOnly: false, out int minMergeRow, out int maxMergeRow);
        Dictionary<int, double> effectiveColWidths = BuildEffectiveColumnWidths(root, ns, patchBuffer);

        double GetColWidth(int col) =>
            effectiveColWidths.TryGetValue(col, out double w) && w > 0 ? w : 8.43;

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

        // 1. Scan template XML rows
        XElement? sheetData = root.Element(ns + "sheetData");
        if (sheetData is not null)
        {
            XName rowName = ns + "row";
            XName cName = ns + "c";
            XName vName = ns + "v";
            XName isName = ns + "is";
            int fallbackRow = 1;

            foreach (XElement rowEl in sheetData.Elements(rowName))
            {
                int rowNum = ParseRowNumber(rowEl, fallbackRow);
                fallbackRow = rowNum + 1;

                string? htAttr = rowEl.Attribute("ht")?.Value;
                if (!string.IsNullOrEmpty(htAttr) &&
                    double.TryParse(htAttr, NumberStyles.Float, CultureInfo.InvariantCulture, out double existingHt) &&
                    existingHt > 0)
                {
                    rowExistingHeights[rowNum] = existingHt;
                }

                RowPatchBuffer? patchRow = patchBuffer.GetRowOrNull(rowNum);
                bool checkMerges = verticalMerges.Count > 0 && rowNum >= minMergeRow && rowNum <= maxMergeRow;
                int fallbackCol = 1;

                foreach (XElement cellEl in rowEl.Elements(cName))
                {
                    int colNum = ParseCellColumn(cellEl, fallbackCol);
                    fallbackCol = colNum + 1;

                    if (checkMerges && IsInRanges(verticalMerges, rowNum, colNum))
                    {
                        continue;
                    }

                    int baseStyleIdx = ParseStyleIndex(cellEl);
                    if (patchRow is not null && patchRow.TryGetCell(colNum, out CellPatch patch))
                    {
                        if (patch.Kind != CellPatchKind.StyleOnly)
                        {
                            continue;
                        }

                        int mergedStyleIdx = patch.Style is not null
                            ? styleComposer.ResolveStyle(baseStyleIdx, patch.Style)
                            : baseStyleIdx;
                        string? text = ReadXmlCellText(cellEl, vName, isName, sharedStrings);
                        if (!string.IsNullOrEmpty(text))
                        {
                            StyleMetrics m = styleComposer.GetStyleMetrics(mergedStyleIdx);
                            RecordHeight(rowNum, EstimateTextRowHeight(text, m, GetColWidth(colNum)));
                        }

                        continue;
                    }

                    string? xmlText = ReadXmlCellText(cellEl, vName, isName, sharedStrings);
                    if (!string.IsNullOrEmpty(xmlText))
                    {
                        StyleMetrics m = styleComposer.GetStyleMetrics(baseStyleIdx);
                        RecordHeight(rowNum, EstimateTextRowHeight(xmlText, m, GetColWidth(colNum)));
                    }
                }
            }
        }

        // 2. Scan patched cells
        if (patchBuffer.HasAnyCellPatches)
        {
            int maxRow = patchBuffer.MaxActiveRow;
            for (int r = 1; r <= maxRow; r++)
            {
                RowPatchBuffer? rowBuf = patchBuffer.GetRowOrNull(r);
                if (rowBuf is null || rowBuf.Count == 0)
                {
                    continue;
                }

                if (rowBuf.ExplicitHeight.HasValue)
                {
                    rowExistingHeights[r] = rowBuf.ExplicitHeight.Value;
                }

                bool checkMerges = verticalMerges.Count > 0 && r >= minMergeRow && r <= maxMergeRow;
                ReadOnlySpan<CellPatch> cells = rowBuf.Cells;
                for (int i = 0; i < cells.Length; i++)
                {
                    ref readonly CellPatch patch = ref cells[i];
                    if (patch.Kind != CellPatchKind.SharedString)
                    {
                        continue;
                    }

                    if (checkMerges && IsInRanges(verticalMerges, r, patch.Column))
                    {
                        continue;
                    }

                    string text = sharedStrings.GetTextOrEmpty((int)patch.Int64OrSstValue);
                    if (string.IsNullOrEmpty(text))
                    {
                        continue;
                    }

                    int styleIdx = patch.ResolvedBase0Style >= 0
                        ? patch.ResolvedBase0Style
                        : (patch.Style is not null ? styleComposer.ResolveStyle(0, patch.Style) : 0);
                    StyleMetrics m = styleComposer.GetStyleMetrics(styleIdx);
                    RecordHeight(r, EstimateTextRowHeight(text, m, GetColWidth(patch.Column)));
                }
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
                if (currentLine > maxLine)
                {
                    maxLine = currentLine;
                }

                currentLine = 0;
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

        // Inspect positive format section before ';'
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
            return 1.9;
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

    private static List<CellRange> LoadMergeRanges(
        XElement worksheetRoot,
        XNamespace ns,
        bool horizontalOnly,
        out int minRow,
        out int maxRow)
    {
        List<CellRange> ranges = [];
        minRow = int.MaxValue;
        maxRow = 0;

        XElement? mergeCellsEl = worksheetRoot.Element(ns + "mergeCells");
        if (mergeCellsEl is null)
        {
            return ranges;
        }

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

            ranges.Add(range);
            if (range.Start.Row < minRow)
            {
                minRow = range.Start.Row;
            }

            if (range.End.Row > maxRow)
            {
                maxRow = range.End.Row;
            }
        }

        return ranges;
    }

    private static bool IsInRanges(List<CellRange> ranges, int row, int col)
    {
        for (int i = 0; i < ranges.Count; i++)
        {
            CellRange r = ranges[i];
            if (row >= r.Start.Row && row <= r.End.Row && col >= r.Start.Column && col <= r.End.Column)
            {
                return true;
            }
        }

        return false;
    }

    private static Dictionary<int, double> BuildEffectiveColumnWidths(
        XElement worksheetRoot,
        XNamespace ns,
        WorksheetPatchBuffer patchBuffer)
    {
        Dictionary<int, double> widths = [];
        XElement? colsEl = worksheetRoot.Element(ns + "cols");
        if (colsEl is not null)
        {
            foreach (XElement colEl in colsEl.Elements(ns + "col"))
            {
                if (int.TryParse(colEl.Attribute("min")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int min) &&
                    int.TryParse(colEl.Attribute("max")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int max) &&
                    double.TryParse(colEl.Attribute("width")?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double w))
                {
                    int clampedMax = Math.Min(max, min + 512);
                    for (int c = min; c <= clampedMax; c++)
                    {
                        widths[c] = w;
                    }
                }
            }
        }

        foreach (KeyValuePair<int, double> kvp in patchBuffer.ColumnWidths)
        {
            widths[kvp.Key] = kvp.Value;
        }

        return widths;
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
}
