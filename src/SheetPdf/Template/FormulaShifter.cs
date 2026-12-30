using System.Globalization;
using System.Text;

namespace SheetPdf.Template;

/// <summary>
/// Lexes and rewrites OpenXML formula expressions and workbook defined-name ranges when a repeating
/// worksheet row expands or contracts, while ignoring string literals, function names, and unrelated sheets.
/// </summary>
internal static class FormulaShifter
{
    private static readonly HashSet<string> ZeroableAggregateFunctions = new(StringComparer.OrdinalIgnoreCase)
    {
        "SUM",
        "COUNT",
        "COUNTA",
        "COUNTBLANK",
        "AVERAGE",
        "MIN",
        "MAX",
        "SUBTOTAL"
    };

    public static string OffsetSharedFormula(string masterFormula, int rowOffset, int columnOffset)
    {
        if (string.IsNullOrEmpty(masterFormula) || (rowOffset == 0 && columnOffset == 0))
        {
            return masterFormula;
        }

        List<FormulaRefSpan> spans = ScanReferences(masterFormula);
        if (spans.Count == 0)
        {
            return masterFormula;
        }

        StringBuilder sb = new(masterFormula.Length + 16);
        int cursor = 0;

        foreach (FormulaRefSpan span in spans)
        {
            sb.Append(masterFormula, cursor, span.RefStartIndex - cursor);

            if (span.IsRange)
            {
                CellAddress newStart = OffsetRelativeAddress(span.Start, rowOffset, columnOffset);
                CellAddress newEnd = OffsetRelativeAddress(span.End, rowOffset, columnOffset);
                sb.Append(newStart.ToString()).Append(':').Append(newEnd.ToString());
            }
            else
            {
                CellAddress shifted = OffsetRelativeAddress(span.Start, rowOffset, columnOffset);
                sb.Append(shifted.ToString());
            }

            cursor = span.EndIndex;
        }

        sb.Append(masterFormula, cursor, masterFormula.Length - cursor);
        return sb.ToString();
    }

    public static string ShiftRowsInRange(
        string formula,
        string targetSheetName,
        int minRow,
        int maxRow,
        int rowDelta,
        bool isCurrentSheet = true)
    {
        if (string.IsNullOrEmpty(formula) || rowDelta == 0)
        {
            return formula;
        }

        List<FormulaRefSpan> spans = ScanReferences(formula);
        if (spans.Count == 0)
        {
            return formula;
        }

        StringBuilder sb = new(formula.Length + 16);
        int cursor = 0;

        foreach (FormulaRefSpan span in spans)
        {
            if (!TargetsSheet(span.SheetPrefix, targetSheetName, isCurrentSheet))
            {
                continue;
            }

            sb.Append(formula, cursor, span.RefStartIndex - cursor);

            if (span.IsRange)
            {
                CellAddress newStart = (span.Start.Row >= minRow && span.Start.Row <= maxRow)
                    ? ShiftRowPhysical(span.Start, rowDelta)
                    : span.Start;
                CellAddress newEnd = (span.End.Row >= minRow && span.End.Row <= maxRow)
                    ? ShiftRowPhysical(span.End, rowDelta)
                    : span.End;
                sb.Append(newStart.ToString()).Append(':').Append(newEnd.ToString());
            }
            else
            {
                CellAddress shifted = (span.Start.Row >= minRow && span.Start.Row <= maxRow)
                    ? ShiftRowPhysical(span.Start, rowDelta)
                    : span.Start;
                sb.Append(shifted.ToString());
            }

            cursor = span.EndIndex;
        }

        if (cursor == 0)
        {
            return formula;
        }

        sb.Append(formula, cursor, formula.Length - cursor);
        return sb.ToString();
    }

    public static string ShiftIntraRowFormula(
        string formula,
        string targetSheetName,
        int templateRow,
        int itemOffset,
        int totalDelta)
    {
        if (string.IsNullOrEmpty(formula) || (itemOffset == 0 && totalDelta == 0))
        {
            return formula;
        }

        List<FormulaRefSpan> spans = ScanReferences(formula);
        if (spans.Count == 0)
        {
            return formula;
        }

        StringBuilder sb = new(formula.Length + 16);
        int cursor = 0;

        foreach (FormulaRefSpan span in spans)
        {
            if (!TargetsSheet(span.SheetPrefix, targetSheetName, isCurrentSheet: true))
            {
                continue;
            }

            sb.Append(formula, cursor, span.RefStartIndex - cursor);

            if (span.IsRange)
            {
                // Full-table pinned range inside an intra-row formula (e.g., =F10/SUM($F$10:$F$10) or =RANK(F10,$F$10:$F$10)):
                // both endpoints are $-row-locked across templateRow, so expand the end bound across the generated table.
                if (totalDelta > 0 &&
                    span.Start.IsRowAbsolute &&
                    span.End.IsRowAbsolute &&
                    span.Start.Row <= templateRow &&
                    span.End.Row >= templateRow)
                {
                    CellAddress newStart = span.Start;
                    CellAddress newEnd = ShiftRowPhysical(span.End, totalDelta);
                    sb.Append(newStart.ToString()).Append(':').Append(newEnd.ToString());
                }
                else
                {
                    CellAddress newStart = ShiftIntraRowEndpoint(span.Start, templateRow, itemOffset, totalDelta);
                    CellAddress newEnd = ShiftIntraRowEndpoint(span.End, templateRow, itemOffset, totalDelta);
                    sb.Append(newStart.ToString()).Append(':').Append(newEnd.ToString());
                }
            }
            else
            {
                CellAddress shifted = ShiftIntraRowEndpoint(span.Start, templateRow, itemOffset, totalDelta);
                sb.Append(shifted.ToString());
            }

            cursor = span.EndIndex;
        }

        if (cursor == 0)
        {
            return formula;
        }

        sb.Append(formula, cursor, formula.Length - cursor);
        return sb.ToString();
    }

    public static string ShiftWorksheetFormula(
        string formula,
        string targetSheetName,
        bool isTargetSheet,
        int templateRow,
        int itemCount,
        EmptyCollectionBehavior emptyBehavior)
    {
        if (string.IsNullOrEmpty(formula))
        {
            return formula;
        }

        if (itemCount == 0 && emptyBehavior == EmptyCollectionBehavior.KeepBlankRow)
        {
            return formula;
        }

        int delta = itemCount == 0 ? -1 : itemCount - 1;
        if (delta == 0)
        {
            return formula;
        }

        // First, if RemoveRow deleted templateRow (delta == -1), rewrite single-row aggregate calls like SUM(F10:F10) to 0
        string working = formula;
        if (itemCount == 0 && emptyBehavior == EmptyCollectionBehavior.RemoveRow)
        {
            working = RewriteDeletedRowAggregates(working, targetSheetName, isTargetSheet, templateRow);
        }

        List<FormulaRefSpan> spans = ScanReferences(working);
        if (spans.Count == 0)
        {
            return working;
        }

        StringBuilder sb = new(working.Length + 16);
        int cursor = 0;

        foreach (FormulaRefSpan span in spans)
        {
            if (!TargetsSheet(span.SheetPrefix, targetSheetName, isCurrentSheet: isTargetSheet))
            {
                continue;
            }

            if (span.IsRange)
            {
                CellAddress start = span.Start;
                CellAddress end = span.End;

                if (end.Row < templateRow)
                {
                    continue;
                }

                sb.Append(working, cursor, span.StartIndex - cursor);

                if (delta > 0)
                {
                    // Physical expansion of templateRow into [templateRow .. templateRow + delta]
                    sb.Append(span.SheetPrefixWithBang);
                    CellAddress newStart = start.Row > templateRow ? ShiftRowPhysical(start, delta) : start;
                    CellAddress newEnd = end.Row >= templateRow ? ShiftRowPhysical(end, delta) : end;
                    sb.Append(newStart.ToString()).Append(':').Append(newEnd.ToString());
                }
                else
                {
                    // Physical deletion of templateRow (delta == -1)
                    if (start.Row == templateRow && end.Row == templateRow)
                    {
                        sb.Append('0');
                    }
                    else
                    {
                        sb.Append(span.SheetPrefixWithBang);
                        int newStartRow = start.Row > templateRow ? start.Row - 1 : start.Row;
                        int newEndRow = end.Row >= templateRow ? Math.Max(newStartRow, end.Row - 1) : end.Row;
                        CellAddress newStart = new(newStartRow, start.Column, start.IsColumnAbsolute, start.IsRowAbsolute);
                        CellAddress newEnd = new(newEndRow, end.Column, end.IsColumnAbsolute, end.IsRowAbsolute);
                        sb.Append(newStart.ToString()).Append(':').Append(newEnd.ToString());
                    }
                }

                cursor = span.EndIndex;
            }
            else
            {
                CellAddress addr = span.Start;
                if (addr.Row < templateRow)
                {
                    continue;
                }

                if (addr.Row == templateRow && delta > 0)
                {
                    continue;
                }

                sb.Append(working, cursor, span.StartIndex - cursor);

                if (addr.Row == templateRow && delta < 0)
                {
                    sb.Append('0');
                }
                else
                {
                    sb.Append(span.SheetPrefixWithBang);
                    sb.Append(ShiftRowPhysical(addr, delta).ToString());
                }

                cursor = span.EndIndex;
            }
        }

        if (cursor == 0)
        {
            return working;
        }

        sb.Append(working, cursor, working.Length - cursor);
        return sb.ToString();
    }

    public static string ShiftDefinedNameFormula(
        string definedNameFormula,
        string targetSheetName,
        int templateRow,
        int delta)
    {
        if (string.IsNullOrWhiteSpace(definedNameFormula) || delta == 0)
        {
            return definedNameFormula;
        }

        List<string> clauses = SplitTopLevelCommas(definedNameFormula);
        bool anyChanged = false;

        for (int i = 0; i < clauses.Count; i++)
        {
            string clause = clauses[i];
            if (TryShiftDefinedNameClause(clause, targetSheetName, templateRow, delta, out string shiftedClause))
            {
                clauses[i] = shiftedClause;
                anyChanged = true;
            }
        }

        return anyChanged ? string.Join(",", clauses) : definedNameFormula;
    }

    private static bool TryShiftDefinedNameClause(
        string clause,
        string targetSheetName,
        int templateRow,
        int delta,
        out string shiftedClause)
    {
        shiftedClause = clause;
        string trimmed = clause.Trim();
        int bangIndex = FindSheetBangIndex(trimmed);
        if (bangIndex <= 0 || bangIndex >= trimmed.Length - 1)
        {
            return false;
        }

        string sheetPrefix = trimmed[..bangIndex];
        if (!TargetsSheet(sheetPrefix, targetSheetName, isCurrentSheet: false))
        {
            return false;
        }

        string refPart = trimmed[(bangIndex + 1)..];

        // Case 1: Standard A1 or A1:F16 cell/range reference
        if (CellRange.TryParse(refPart, out CellRange range))
        {
            if (range.End.Row < templateRow)
            {
                return false;
            }

            int newStartRow = range.Start.Row > templateRow
                ? Math.Max(1, range.Start.Row + delta)
                : range.Start.Row;

            int newEndRow = range.End.Row >= templateRow
                ? Math.Max(newStartRow, range.End.Row + delta)
                : range.End.Row;

            CellAddress newStart = new(newStartRow, range.Start.Column, range.Start.IsColumnAbsolute, range.Start.IsRowAbsolute);
            CellAddress newEnd = new(newEndRow, range.End.Column, range.End.IsColumnAbsolute, range.End.IsRowAbsolute);
            bool wasSingleCell = !refPart.Contains(':', StringComparison.Ordinal);

            string formattedRef = wasSingleCell
                ? newStart.ToString()
                : string.Concat(newStart.ToString(), ":", newEnd.ToString());

            shiftedClause = string.Concat(sheetPrefix, "!", formattedRef);
            return !string.Equals(shiftedClause, trimmed, StringComparison.Ordinal);
        }

        // Case 2: Whole-row range such as Report!$6:$6
        if (TryParseWholeRowRange(refPart, out bool startAbs, out int rowStart, out bool endAbs, out int rowEnd))
        {
            if (rowEnd < templateRow)
            {
                return false;
            }

            int newRowStart = rowStart > templateRow ? Math.Max(1, rowStart + delta) : rowStart;
            int newRowEnd = rowEnd >= templateRow ? Math.Max(newRowStart, rowEnd + delta) : rowEnd;

            string left = string.Concat(startAbs ? "$" : string.Empty, newRowStart.ToString(CultureInfo.InvariantCulture));
            string right = string.Concat(endAbs ? "$" : string.Empty, newRowEnd.ToString(CultureInfo.InvariantCulture));
            shiftedClause = string.Concat(sheetPrefix, "!", left, ":", right);
            return !string.Equals(shiftedClause, trimmed, StringComparison.Ordinal);
        }

        return false;
    }

    private static bool TryParseWholeRowRange(
        string text,
        out bool startAbs,
        out int startRow,
        out bool endAbs,
        out int endRow)
    {
        startAbs = false;
        startRow = 0;
        endAbs = false;
        endRow = 0;

        int colon = text.IndexOf(':', StringComparison.Ordinal);
        if (colon <= 0 || colon >= text.Length - 1)
        {
            return false;
        }

        ReadOnlySpan<char> left = text.AsSpan(0, colon);
        ReadOnlySpan<char> right = text.AsSpan(colon + 1);

        if (!left.IsEmpty && left[0] == '$')
        {
            startAbs = true;
            left = left[1..];
        }

        if (!right.IsEmpty && right[0] == '$')
        {
            endAbs = true;
            right = right[1..];
        }

        if (!int.TryParse(left, NumberStyles.None, CultureInfo.InvariantCulture, out startRow) ||
            !int.TryParse(right, NumberStyles.None, CultureInfo.InvariantCulture, out endRow))
        {
            return false;
        }

        return startRow >= 1 && endRow >= startRow && endRow <= CellAddress.MaxRow;
    }

    private static string RewriteDeletedRowAggregates(
        string formula,
        string targetSheetName,
        bool isTargetSheet,
        int deletedRow)
    {
        List<FormulaRefSpan> spans = ScanReferences(formula);
        if (spans.Count == 0)
        {
            return formula;
        }

        StringBuilder sb = new(formula.Length);
        int cursor = 0;

        foreach (FormulaRefSpan span in spans)
        {
            if (!TargetsSheet(span.SheetPrefix, targetSheetName, isCurrentSheet: isTargetSheet))
            {
                continue;
            }

            bool onlyDeletedRow = span.IsRange
                ? span.Start.Row == deletedRow && span.End.Row == deletedRow
                : span.Start.Row == deletedRow;

            if (!onlyDeletedRow)
            {
                continue;
            }

            if (TryFindEnclosingAggregateCall(formula, span, out int callStart, out int callEnd))
            {
                if (callStart >= cursor)
                {
                    sb.Append(formula, cursor, callStart - cursor);
                    sb.Append('0');
                    cursor = callEnd;
                }
            }
        }

        if (cursor == 0)
        {
            return formula;
        }

        sb.Append(formula, cursor, formula.Length - cursor);
        return sb.ToString();
    }

    private static bool TryFindEnclosingAggregateCall(
        string formula,
        FormulaRefSpan span,
        out int callStart,
        out int callEnd)
    {
        callStart = 0;
        callEnd = 0;

        // Allow whitespace around sole argument (or second argument in SUBTOTAL(9, F10:F10))
        int right = span.EndIndex;
        while (right < formula.Length && char.IsWhiteSpace(formula[right]))
        {
            right++;
        }

        if (right >= formula.Length || formula[right] != ')')
        {
            return false;
        }

        int left = span.StartIndex - 1;
        while (left >= 0 && char.IsWhiteSpace(formula[left]))
        {
            left--;
        }

        // Handle SUBTOTAL(funcNum, Ref)
        bool allowFirstNumericArg = false;
        if (left >= 0 && (formula[left] == ',' || formula[left] == ';'))
        {
            int commaPos = left;
            int p = commaPos - 1;
            while (p >= 0 && char.IsWhiteSpace(formula[p]))
            {
                p--;
            }

            while (p >= 0 && char.IsAsciiDigit(formula[p]))
            {
                p--;
                allowFirstNumericArg = true;
            }

            while (p >= 0 && char.IsWhiteSpace(formula[p]))
            {
                p--;
            }

            if (allowFirstNumericArg)
            {
                left = p;
            }
        }

        if (left <= 0 || formula[left] != '(')
        {
            return false;
        }

        int nameEnd = left;
        int nameStart = nameEnd - 1;
        while (nameStart >= 0 && (char.IsLetterOrDigit(formula[nameStart]) || formula[nameStart] == '_' || formula[nameStart] == '.'))
        {
            nameStart--;
        }

        nameStart++;
        if (nameStart >= nameEnd)
        {
            return false;
        }

        string funcName = formula[nameStart..nameEnd];
        if (funcName.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase))
        {
            funcName = funcName[6..];
        }

        if (allowFirstNumericArg && !string.Equals(funcName, "SUBTOTAL", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        if (!ZeroableAggregateFunctions.Contains(funcName))
        {
            return false;
        }

        callStart = nameStart;
        callEnd = right + 1;
        return true;
    }

    private static CellAddress ShiftIntraRowEndpoint(CellAddress addr, int templateRow, int itemOffset, int totalDelta)
    {
        if (addr.Row == templateRow)
        {
            return addr.IsRowAbsolute
                ? addr
                : new CellAddress(addr.Row + itemOffset, addr.Column, addr.IsColumnAbsolute, addr.IsRowAbsolute);
        }

        if (addr.Row > templateRow && totalDelta != 0)
        {
            return ShiftRowPhysical(addr, totalDelta);
        }

        return addr;
    }

    private static CellAddress OffsetRelativeAddress(CellAddress addr, int rowOffset, int columnOffset)
    {
        int newRow = addr.IsRowAbsolute
            ? addr.Row
            : Math.Clamp(addr.Row + rowOffset, 1, CellAddress.MaxRow);

        int newCol = addr.IsColumnAbsolute
            ? addr.Column
            : Math.Clamp(addr.Column + columnOffset, 1, CellAddress.MaxColumn);

        return new CellAddress(newRow, newCol, addr.IsColumnAbsolute, addr.IsRowAbsolute);
    }

    private static CellAddress ShiftRowPhysical(CellAddress addr, int delta) =>
        new(Math.Max(1, addr.Row + delta), addr.Column, addr.IsColumnAbsolute, addr.IsRowAbsolute);

    private static bool TargetsSheet(string? sheetPrefix, string targetSheetName, bool isCurrentSheet)
    {
        if (string.IsNullOrEmpty(sheetPrefix))
        {
            return isCurrentSheet;
        }

        // External workbook references such as [Other.xlsx]Sheet1!A1 must never be mutated
        if (sheetPrefix.Contains('[', StringComparison.Ordinal) || sheetPrefix.Contains(']', StringComparison.Ordinal))
        {
            return false;
        }

        // 3D spans such as Sheet1:Sheet3!A1 are left intact
        if (UnquoteSheetName(sheetPrefix).Contains(':', StringComparison.Ordinal) &&
            !sheetPrefix.StartsWith('\''))
        {
            return false;
        }

        string cleanSheet = UnquoteSheetName(sheetPrefix);
        return string.Equals(cleanSheet, targetSheetName, StringComparison.OrdinalIgnoreCase);
    }

    private static string UnquoteSheetName(string rawSheet)
    {
        ReadOnlySpan<char> span = rawSheet.AsSpan().Trim();
        if (span.Length >= 2 && span[0] == '\'' && span[^1] == '\'')
        {
            return span[1..^1].ToString().Replace("''", "'", StringComparison.Ordinal);
        }

        return span.ToString();
    }

    private static int FindSheetBangIndex(string clause)
    {
        bool inQuotes = false;
        for (int i = 0; i < clause.Length; i++)
        {
            char ch = clause[i];
            if (ch == '\'')
            {
                if (inQuotes && i + 1 < clause.Length && clause[i + 1] == '\'')
                {
                    i++;
                    continue;
                }

                inQuotes = !inQuotes;
            }
            else if (ch == '!' && !inQuotes)
            {
                return i;
            }
        }

        return -1;
    }

    private static List<string> SplitTopLevelCommas(string text)
    {
        List<string> parts = [];
        bool inSingleQuotes = false;
        int start = 0;

        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];
            if (ch == '\'')
            {
                if (inSingleQuotes && i + 1 < text.Length && text[i + 1] == '\'')
                {
                    i++;
                    continue;
                }

                inSingleQuotes = !inSingleQuotes;
            }
            else if (ch == ',' && !inSingleQuotes)
            {
                parts.Add(text[start..i]);
                start = i + 1;
            }
        }

        parts.Add(text[start..]);
        return parts;
    }

    private static List<FormulaRefSpan> ScanReferences(string formula)
    {
        List<FormulaRefSpan> results = [];
        int i = 0;
        int len = formula.Length;

        while (i < len)
        {
            char ch = formula[i];

            // 1. Skip double-quoted string literals ("..." with "" escaping)
            if (ch == '"')
            {
                i++;
                while (i < len)
                {
                    if (formula[i] == '"')
                    {
                        i++;
                        if (i < len && formula[i] == '"')
                        {
                            i++;
                            continue;
                        }

                        break;
                    }

                    i++;
                }

                continue;
            }

            // 2. Check optional quoted sheet prefix: 'Sheet Name'!
            if (ch == '\'')
            {
                int quoteStart = i;
                i++;
                bool closed = false;
                while (i < len)
                {
                    if (formula[i] == '\'')
                    {
                        if (i + 1 < len && formula[i + 1] == '\'')
                        {
                            i += 2;
                            continue;
                        }

                        i++;
                        closed = true;
                        break;
                    }

                    i++;
                }

                if (closed && i < len && formula[i] == '!')
                {
                    string sheetPrefix = formula[quoteStart..i];
                    int refStart = i + 1;
                    if (TryScanA1OrRangeAt(formula, refStart, out CellAddress startAddr, out CellAddress endAddr, out bool isRange, out int afterRef))
                    {
                        results.Add(new FormulaRefSpan(
                            quoteStart,
                            refStart,
                            afterRef,
                            sheetPrefix,
                            startAddr,
                            endAddr,
                            isRange));
                        i = afterRef;
                    }
                    else
                    {
                        i = refStart;
                    }
                }

                continue;
            }

            // 3. Check unquoted token start (sheet prefix or cell reference)
            if (ch == '$' || IsAsciiLetter(ch) || ch == '[')
            {
                if (i > 0 && IsIdentifierBoundaryChar(formula[i - 1]))
                {
                    i++;
                    continue;
                }

                // Check unquoted sheet prefix (e.g., Invoice!F10 or [Book.xlsx]Sheet1!A1)
                if (ch != '$' && TryScanUnquotedSheetPrefix(formula, i, out string unquotedPrefix, out int bangPos))
                {
                    int refStart = bangPos + 1;
                    if (TryScanA1OrRangeAt(formula, refStart, out CellAddress startAddr, out CellAddress endAddr, out bool isRange, out int afterRef))
                    {
                        results.Add(new FormulaRefSpan(
                            i,
                            refStart,
                            afterRef,
                            unquotedPrefix,
                            startAddr,
                            endAddr,
                            isRange));
                        i = afterRef;
                        continue;
                    }

                    i = refStart;
                    continue;
                }

                // Unqualified cell or range reference on current worksheet
                if (ch != '[' && TryScanA1OrRangeAt(formula, i, out CellAddress sAddr, out CellAddress eAddr, out bool rangeFlag, out int nextPos))
                {
                    results.Add(new FormulaRefSpan(
                        i,
                        i,
                        nextPos,
                        null,
                        sAddr,
                        eAddr,
                        rangeFlag));
                    i = nextPos;
                    continue;
                }
            }

            i++;
        }

        return results;
    }

    private static bool TryScanUnquotedSheetPrefix(string formula, int start, out string prefix, out int bangPos)
    {
        prefix = string.Empty;
        bangPos = -1;
        int i = start;
        int len = formula.Length;

        if (formula[i] == '[')
        {
            int closeBracket = formula.IndexOf(']', i + 1);
            if (closeBracket < 0)
            {
                return false;
            }

            i = closeBracket + 1;
        }

        int nameStart = i;
        while (i < len && (char.IsLetterOrDigit(formula[i]) || formula[i] == '_' || formula[i] == '.'))
        {
            i++;
        }

        if (i > nameStart && i < len && formula[i] == '!')
        {
            prefix = formula[start..i];
            bangPos = i;
            return true;
        }

        return false;
    }

    private static bool TryScanA1OrRangeAt(
        string formula,
        int start,
        out CellAddress firstAddr,
        out CellAddress secondAddr,
        out bool isRange,
        out int nextIndex)
    {
        firstAddr = default;
        secondAddr = default;
        isRange = false;
        nextIndex = start;

        if (!TryScanSingleA1At(formula, start, out firstAddr, out int afterFirst))
        {
            return false;
        }

        if (afterFirst < formula.Length && formula[afterFirst] == ':')
        {
            if (TryScanSingleA1At(formula, afterFirst + 1, out secondAddr, out int afterSecond))
            {
                CellRange normalized = new(firstAddr, secondAddr);
                firstAddr = normalized.Start;
                secondAddr = normalized.End;
                isRange = true;
                nextIndex = afterSecond;
                return true;
            }
        }

        secondAddr = firstAddr;
        nextIndex = afterFirst;
        return true;
    }

    private static bool TryScanSingleA1At(
        string formula,
        int start,
        out CellAddress address,
        out int afterAddress)
    {
        address = default;
        afterAddress = start;
        int i = start;
        int len = formula.Length;

        if (i >= len)
        {
            return false;
        }

        if (formula[i] == '$')
        {
            i++;
        }

        int colStart = i;
        while (i < len && IsAsciiLetter(formula[i]))
        {
            i++;
        }

        int colLen = i - colStart;
        if (colLen < 1 || colLen > 3)
        {
            return false;
        }

        if (i < len && formula[i] == '$')
        {
            i++;
        }

        int rowStart = i;
        while (i < len && char.IsAsciiDigit(formula[i]))
        {
            i++;
        }

        int rowLen = i - rowStart;
        if (rowLen < 1 || rowLen > 7)
        {
            return false;
        }

        // Reject function calls like LOG10(...), structured refs, or trailing identifier chars like F10_Total
        if (i < len)
        {
            char next = formula[i];
            if (next == '(' || next == '[' || IsIdentifierBoundaryChar(next))
            {
                return false;
            }
        }

        if (!CellAddress.TryParse(formula.AsSpan(start, i - start), out address))
        {
            return false;
        }

        afterAddress = i;
        return true;
    }

    private static bool IsAsciiLetter(char ch) =>
        (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z');

    private static bool IsIdentifierBoundaryChar(char ch) =>
        char.IsLetterOrDigit(ch) || ch == '_' || ch == '.' || ch == '\\' || ch == ']';

    private readonly record struct FormulaRefSpan(
        int StartIndex,
        int RefStartIndex,
        int EndIndex,
        string? SheetPrefix,
        CellAddress Start,
        CellAddress End,
        bool IsRange)
    {
        public string SheetPrefixWithBang =>
            string.IsNullOrEmpty(SheetPrefix) ? string.Empty : string.Concat(SheetPrefix, "!");
    }
}
