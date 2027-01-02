using SheetPdf.OpenXml;

namespace SheetPdf.Bridge;

/// <summary>
/// Conditional aggregate worksheet functions (<c>COUNTIF</c>, <c>SUMIF</c>, <c>COUNTIFS</c>, <c>SUMIFS</c>)
/// built on <see cref="FormulaCriteria"/>.
/// Uses sparse sheet-key iteration on large/whole-column ranges so queries such as
/// <c>SUMIF(A1:A1048576, "Paid", B1:B1048576)</c> or <c>COUNTIF(A1:A1048576, "")</c> avoid million-cell scans.
/// </summary>
internal static class FormulaConditionalFunctions
{
    public static FormulaValue? EvalCountIf(
        List<FormulaFunctionArg> args,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        if (args.Count != 2 || !args[0].IsRange)
        {
            return null;
        }

        FormulaValue? rawCriteria = FormulaFunctions.ResolveSingleValue(args[1], evaluator, depth);
        if (!rawCriteria.HasValue)
        {
            return null;
        }

        FormulaCriteria criteria = FormulaCriteria.Parse(rawCriteria.Value);
        string sheetName = args[0].SheetName!;
        CellRange range = args[0].Range;
        long totalCells = (long)range.RowCount * range.ColumnCount;
        Dictionary<CellAddress, ParsedCell> sheetCells = evaluator.GetSheetCells(sheetName);

        long count = 0;
        if (totalCells > sheetCells.Count)
        {
            long visitedPopulated = 0;
            foreach (CellAddress addr in sheetCells.Keys)
            {
                if (addr.Row < range.Start.Row || addr.Row > range.End.Row ||
                    addr.Column < range.Start.Column || addr.Column > range.End.Column)
                {
                    continue;
                }

                visitedPopulated++;
                FormulaValue? cellVal = evaluator.GetCellValueForScalarRef(sheetName, addr, depth);
                if (cellVal.HasValue && criteria.Matches(cellVal.Value))
                {
                    count++;
                }
            }

            if (criteria.Matches(FormulaValue.Empty))
            {
                count += totalCells - visitedPopulated;
            }
        }
        else
        {
            for (int r = range.Start.Row; r <= range.End.Row; r++)
            {
                for (int c = range.Start.Column; c <= range.End.Column; c++)
                {
                    FormulaValue? cellVal = evaluator.GetCellValueForScalarRef(sheetName, new CellAddress(r, c), depth);
                    if (cellVal.HasValue && criteria.Matches(cellVal.Value))
                    {
                        count++;
                    }
                }
            }
        }

        return FormulaValue.FromNumber(count);
    }

    public static FormulaValue? EvalSumIf(
        List<FormulaFunctionArg> args,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        if (args.Count is < 2 or > 3 || !args[0].IsRange || (args.Count == 3 && !args[2].IsRange))
        {
            return null;
        }

        FormulaValue? rawCriteria = FormulaFunctions.ResolveSingleValue(args[1], evaluator, depth);
        if (!rawCriteria.HasValue)
        {
            return null;
        }

        FormulaCriteria criteria = FormulaCriteria.Parse(rawCriteria.Value);
        string critSheet = args[0].SheetName!;
        CellRange critRange = args[0].Range;
        string sumSheet = args.Count == 3 ? args[2].SheetName! : critSheet;
        CellAddress sumStart = args.Count == 3 ? args[2].Range.Start : critRange.Start;

        // Excel always sizes sum_range to match criteria_range starting at sum_range's top-left cell.
        long sumEndRow = (long)sumStart.Row + critRange.RowCount - 1;
        long sumEndCol = (long)sumStart.Column + critRange.ColumnCount - 1;
        long totalCells = (long)critRange.RowCount * critRange.ColumnCount;
        Dictionary<CellAddress, ParsedCell> sumCells = evaluator.GetSheetCells(sumSheet);

        double sum = 0.0;
        if (totalCells > sumCells.Count)
        {
            // Unpopulated sum cells contribute 0 regardless of criteria, so iterating populated sum keys
            // stays exact even when criteria matches blank cells (e.g., SUMIF(A:A, "", B:B)).
            foreach (CellAddress sumAddr in sumCells.Keys)
            {
                if (sumAddr.Row < sumStart.Row || sumAddr.Row > sumEndRow ||
                    sumAddr.Column < sumStart.Column || sumAddr.Column > sumEndCol)
                {
                    continue;
                }

                sum += TryContribution(sumSheet, sumAddr, critSheet, critRange.Start, sumStart, criteria, evaluator, depth);
            }
        }
        else
        {
            for (int dr = 0; dr < critRange.RowCount; dr++)
            {
                for (int dc = 0; dc < critRange.ColumnCount; dc++)
                {
                    CellAddress sumAddr = new(sumStart.Row + dr, sumStart.Column + dc);
                    sum += TryContribution(sumSheet, sumAddr, critSheet, critRange.Start, sumStart, criteria, evaluator, depth);
                }
            }
        }

        return double.IsFinite(sum) ? FormulaValue.FromNumber(sum) : null;
    }

    private static double TryContribution(
        string sumSheet,
        CellAddress sumAddr,
        string critSheet,
        CellAddress critStart,
        CellAddress sumStart,
        FormulaCriteria criteria,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        double? numeric = evaluator.TryGetCellNumericForAggregate(sumSheet, sumAddr, depth);
        if (!numeric.HasValue)
        {
            return 0.0;
        }

        CellAddress critAddr = new(
            critStart.Row + (sumAddr.Row - sumStart.Row),
            critStart.Column + (sumAddr.Column - sumStart.Column));
        FormulaValue? critVal = evaluator.GetCellValueForScalarRef(critSheet, critAddr, depth);
        return critVal.HasValue && criteria.Matches(critVal.Value) ? numeric.Value : 0.0;
    }

    private readonly record struct CriteriaPair(string Sheet, CellRange Range, FormulaCriteria Criteria);

    public static FormulaValue? EvalCountIfs(
        List<FormulaFunctionArg> args,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        if (args.Count < 2 || args.Count % 2 != 0 || !args[0].IsRange)
        {
            return null;
        }

        int rows = args[0].Range.RowCount;
        int cols = args[0].Range.ColumnCount;
        List<CriteriaPair>? pairs = TryParseCriteriaPairs(args, 0, rows, cols, evaluator, depth);
        if (pairs is null)
        {
            return null;
        }

        long totalCells = (long)rows * cols;
        int anchorIndex = FindNonBlankAnchor(pairs, evaluator);

        long count = 0;
        if (anchorIndex >= 0 && totalCells > evaluator.GetSheetCells(pairs[anchorIndex].Sheet).Count)
        {
            // At least one criterion rejects blank cells, so only offsets populated in that sheet can match.
            CriteriaPair anchor = pairs[anchorIndex];
            foreach (CellAddress addr in evaluator.GetSheetCells(anchor.Sheet).Keys)
            {
                int dr = addr.Row - anchor.Range.Start.Row;
                int dc = addr.Column - anchor.Range.Start.Column;
                if (dr >= 0 && dr < rows && dc >= 0 && dc < cols && MatchesAllPairs(pairs, dr, dc, evaluator, depth))
                {
                    count++;
                }
            }
        }
        else if (anchorIndex < 0 && totalCells > MaxSheetCellCount(pairs, evaluator))
        {
            // Every criterion matches blank cells; evaluate the union of populated offsets and add the untouched blanks.
            HashSet<(int Dr, int Dc)> populatedOffsets = [];
            foreach (CriteriaPair pair in pairs)
            {
                foreach (CellAddress addr in evaluator.GetSheetCells(pair.Sheet).Keys)
                {
                    int dr = addr.Row - pair.Range.Start.Row;
                    int dc = addr.Column - pair.Range.Start.Column;
                    if (dr >= 0 && dr < rows && dc >= 0 && dc < cols)
                    {
                        populatedOffsets.Add((dr, dc));
                    }
                }
            }

            foreach ((int dr, int dc) in populatedOffsets)
            {
                if (MatchesAllPairs(pairs, dr, dc, evaluator, depth))
                {
                    count++;
                }
            }

            count += totalCells - populatedOffsets.Count;
        }
        else
        {
            for (int dr = 0; dr < rows; dr++)
            {
                for (int dc = 0; dc < cols; dc++)
                {
                    if (MatchesAllPairs(pairs, dr, dc, evaluator, depth))
                    {
                        count++;
                    }
                }
            }
        }

        return FormulaValue.FromNumber(count);
    }

    public static FormulaValue? EvalSumIfs(
        List<FormulaFunctionArg> args,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        if (args.Count < 3 || (args.Count - 1) % 2 != 0 || !args[0].IsRange)
        {
            return null;
        }

        string sumSheet = args[0].SheetName!;
        CellRange sumRange = args[0].Range;
        int rows = sumRange.RowCount;
        int cols = sumRange.ColumnCount;
        List<CriteriaPair>? pairs = TryParseCriteriaPairs(args, 1, rows, cols, evaluator, depth);
        if (pairs is null)
        {
            return null;
        }

        long totalCells = (long)rows * cols;
        Dictionary<CellAddress, ParsedCell> sumCells = evaluator.GetSheetCells(sumSheet);
        double sum = 0.0;

        if (totalCells > sumCells.Count)
        {
            foreach (CellAddress sumAddr in sumCells.Keys)
            {
                int dr = sumAddr.Row - sumRange.Start.Row;
                int dc = sumAddr.Column - sumRange.Start.Column;
                if (dr < 0 || dr >= rows || dc < 0 || dc >= cols)
                {
                    continue;
                }

                double? numeric = evaluator.TryGetCellNumericForAggregate(sumSheet, sumAddr, depth);
                if (numeric.HasValue && MatchesAllPairs(pairs, dr, dc, evaluator, depth))
                {
                    sum += numeric.Value;
                }
            }
        }
        else
        {
            for (int dr = 0; dr < rows; dr++)
            {
                for (int dc = 0; dc < cols; dc++)
                {
                    CellAddress sumAddr = new(sumRange.Start.Row + dr, sumRange.Start.Column + dc);
                    double? numeric = evaluator.TryGetCellNumericForAggregate(sumSheet, sumAddr, depth);
                    if (numeric.HasValue && MatchesAllPairs(pairs, dr, dc, evaluator, depth))
                    {
                        sum += numeric.Value;
                    }
                }
            }
        }

        return double.IsFinite(sum) ? FormulaValue.FromNumber(sum) : null;
    }

    private static List<CriteriaPair>? TryParseCriteriaPairs(
        List<FormulaFunctionArg> args,
        int startIndex,
        int expectedRows,
        int expectedCols,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        List<CriteriaPair> pairs = new((args.Count - startIndex) / 2);
        for (int i = startIndex; i < args.Count; i += 2)
        {
            FormulaFunctionArg rangeArg = args[i];
            if (!rangeArg.IsRange ||
                rangeArg.Range.RowCount != expectedRows ||
                rangeArg.Range.ColumnCount != expectedCols)
            {
                return null;
            }

            FormulaValue? rawCriteria = FormulaFunctions.ResolveSingleValue(args[i + 1], evaluator, depth);
            if (!rawCriteria.HasValue)
            {
                return null;
            }

            pairs.Add(new CriteriaPair(rangeArg.SheetName!, rangeArg.Range, FormulaCriteria.Parse(rawCriteria.Value)));
        }

        return pairs;
    }

    private static bool MatchesAllPairs(
        List<CriteriaPair> pairs,
        int dr,
        int dc,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        for (int i = 0; i < pairs.Count; i++)
        {
            CriteriaPair pair = pairs[i];
            CellAddress addr = new(pair.Range.Start.Row + dr, pair.Range.Start.Column + dc);
            FormulaValue? cellVal = evaluator.GetCellValueForScalarRef(pair.Sheet, addr, depth);
            if (!cellVal.HasValue || !pair.Criteria.Matches(cellVal.Value))
            {
                return false;
            }
        }

        return true;
    }

    private static int FindNonBlankAnchor(List<CriteriaPair> pairs, ExcelFormulaEvaluator evaluator)
    {
        int bestIndex = -1;
        int bestCount = int.MaxValue;
        for (int i = 0; i < pairs.Count; i++)
        {
            if (pairs[i].Criteria.Matches(FormulaValue.Empty))
            {
                continue;
            }

            int count = evaluator.GetSheetCells(pairs[i].Sheet).Count;
            if (count < bestCount)
            {
                bestCount = count;
                bestIndex = i;
            }
        }

        return bestIndex;
    }

    private static int MaxSheetCellCount(List<CriteriaPair> pairs, ExcelFormulaEvaluator evaluator)
    {
        int max = 0;
        for (int i = 0; i < pairs.Count; i++)
        {
            int count = evaluator.GetSheetCells(pairs[i].Sheet).Count;
            if (count > max)
            {
                max = count;
            }
        }

        return max;
    }
}
