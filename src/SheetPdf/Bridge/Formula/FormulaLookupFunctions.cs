using SheetPdf.OpenXml;

namespace SheetPdf.Bridge;

/// <summary>
/// Lookup and reference worksheet functions (<c>INDEX</c>, <c>MATCH</c>, <c>VLOOKUP</c>).
/// Clamps whole-column scans to populated bounds so expressions such as
/// <c>MATCH("SKU-02", A:A, 0)</c> or <c>VLOOKUP("SKU-02", A:C, 2, FALSE)</c> avoid million-cell loops.
/// </summary>
internal static class FormulaLookupFunctions
{
    private const double Epsilon = 1e-12;

    public static FormulaValue? EvalIndex(
        List<FormulaFunctionArg> args,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        if (args.Count is < 2 or > 3 || !args[0].IsRange)
        {
            return null;
        }

        if (!TryResolvePositiveInt(args[1], evaluator, depth, out int firstIndex))
        {
            return null;
        }

        CellRange range = args[0].Range;
        int rowIndex;
        int colIndex;

        if (args.Count == 2)
        {
            if (range.RowCount == 1 && range.ColumnCount > 1)
            {
                // Excel treats INDEX(1-row-range, n) as selecting column n.
                rowIndex = 1;
                colIndex = firstIndex;
            }
            else if (range.ColumnCount == 1)
            {
                rowIndex = firstIndex;
                colIndex = 1;
            }
            else
            {
                return null;
            }
        }
        else
        {
            if (!TryResolvePositiveInt(args[2], evaluator, depth, out colIndex))
            {
                return null;
            }

            rowIndex = firstIndex;
        }

        if (rowIndex > range.RowCount || colIndex > range.ColumnCount)
        {
            return null;
        }

        CellAddress target = new(range.Start.Row + rowIndex - 1, range.Start.Column + colIndex - 1);
        return evaluator.GetCellValueForScalarRef(args[0].SheetName!, target, depth);
    }

    public static FormulaValue? EvalMatch(
        List<FormulaFunctionArg> args,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        if (args.Count is < 2 or > 3 || !args[1].IsRange)
        {
            return null;
        }

        FormulaValue? rawLookup = FormulaFunctions.ResolveSingleValue(args[0], evaluator, depth);
        if (!rawLookup.HasValue || rawLookup.Value.Kind == FormulaValueKind.Empty)
        {
            return null;
        }

        int matchType = 1;
        if (args.Count == 3)
        {
            FormulaValue? rawType = FormulaFunctions.ResolveSingleValue(args[2], evaluator, depth);
            if (!rawType.HasValue || !rawType.Value.TryGetNumber(out double typeNum))
            {
                return null;
            }

            matchType = typeNum > 0 ? 1 : (typeNum < 0 ? -1 : 0);
        }

        string sheetName = args[1].SheetName!;
        CellRange range = args[1].Range;
        bool isVertical = range.ColumnCount == 1;
        bool isHorizontal = range.RowCount == 1;
        if (!isVertical && !isHorizontal)
        {
            return null;
        }

        int length = GetEffectiveVectorLength(sheetName, range, isVertical, evaluator);
        FormulaValue lookup = rawLookup.Value;
        int bestIndex = -1;

        for (int i = 0; i < length; i++)
        {
            CellAddress addr = isVertical
                ? new CellAddress(range.Start.Row + i, range.Start.Column)
                : new CellAddress(range.Start.Row, range.Start.Column + i);

            FormulaValue? cellVal = evaluator.GetCellValueForScalarRef(sheetName, addr, depth);
            if (!cellVal.HasValue || cellVal.Value.Kind != lookup.Kind)
            {
                continue;
            }

            if (matchType == 0)
            {
                if (IsExactLookupMatch(cellVal.Value, lookup))
                {
                    return FormulaValue.FromNumber(i + 1);
                }
            }
            else
            {
                int cmp = CompareSameKind(cellVal.Value, lookup);
                if (matchType > 0)
                {
                    if (cmp <= 0)
                    {
                        bestIndex = i + 1;
                    }
                    else
                    {
                        break;
                    }
                }
                else
                {
                    if (cmp >= 0)
                    {
                        bestIndex = i + 1;
                    }
                    else
                    {
                        break;
                    }
                }
            }
        }

        return bestIndex > 0 ? FormulaValue.FromNumber(bestIndex) : null;
    }

    public static FormulaValue? EvalVLookup(
        List<FormulaFunctionArg> args,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        if (args.Count is < 3 or > 4 || !args[1].IsRange)
        {
            return null;
        }

        FormulaValue? rawLookup = FormulaFunctions.ResolveSingleValue(args[0], evaluator, depth);
        if (!rawLookup.HasValue || rawLookup.Value.Kind == FormulaValueKind.Empty)
        {
            return null;
        }

        CellRange range = args[1].Range;
        if (!TryResolvePositiveInt(args[2], evaluator, depth, out int colIndex) || colIndex > range.ColumnCount)
        {
            return null;
        }

        bool approximate = true;
        if (args.Count == 4)
        {
            FormulaValue? rawMode = FormulaFunctions.ResolveSingleValue(args[3], evaluator, depth);
            if (!rawMode.HasValue || !rawMode.Value.TryGetBool(out approximate))
            {
                return null;
            }
        }

        string sheetName = args[1].SheetName!;
        int rowCount = GetEffectiveRowCount(sheetName, range, evaluator);
        int targetCol = range.Start.Column + colIndex - 1;
        FormulaValue lookup = rawLookup.Value;
        int bestRow = -1;

        for (int i = 0; i < rowCount; i++)
        {
            int row = range.Start.Row + i;
            FormulaValue? keyVal = evaluator.GetCellValueForScalarRef(sheetName, new CellAddress(row, range.Start.Column), depth);
            if (!keyVal.HasValue || keyVal.Value.Kind != lookup.Kind)
            {
                continue;
            }

            if (!approximate)
            {
                if (IsExactLookupMatch(keyVal.Value, lookup))
                {
                    return evaluator.GetCellValueForScalarRef(sheetName, new CellAddress(row, targetCol), depth);
                }
            }
            else
            {
                int cmp = CompareSameKind(keyVal.Value, lookup);
                if (cmp <= 0)
                {
                    bestRow = row;
                }
                else
                {
                    break;
                }
            }
        }

        return bestRow > 0
            ? evaluator.GetCellValueForScalarRef(sheetName, new CellAddress(bestRow, targetCol), depth)
            : null;
    }

    internal static bool IsExactLookupMatch(FormulaValue cell, FormulaValue lookup)
    {
        if (cell.Kind != lookup.Kind)
        {
            return false;
        }

        return lookup.Kind switch
        {
            FormulaValueKind.Number => Math.Abs(cell.NumberValue - lookup.NumberValue) <= Epsilon,
            FormulaValueKind.Boolean => cell.BoolValue == lookup.BoolValue,
            FormulaValueKind.Text => FormulaCriteria.MatchesWildcard(cell.TextValue, lookup.TextValue),
            _ => false
        };
    }

    internal static int CompareSameKind(FormulaValue cell, FormulaValue lookup)
    {
        return lookup.Kind switch
        {
            FormulaValueKind.Number => Math.Abs(cell.NumberValue - lookup.NumberValue) <= Epsilon
                ? 0
                : cell.NumberValue.CompareTo(lookup.NumberValue),
            FormulaValueKind.Text => string.Compare(cell.TextValue, lookup.TextValue, StringComparison.OrdinalIgnoreCase),
            FormulaValueKind.Boolean => cell.BoolValue.CompareTo(lookup.BoolValue),
            _ => 0
        };
    }

    internal static int GetEffectiveRowCount(string sheetName, CellRange range, ExcelFormulaEvaluator evaluator)
    {
        Dictionary<CellAddress, ParsedCell> sheetCells = evaluator.GetSheetCells(sheetName);
        if (range.RowCount <= sheetCells.Count)
        {
            return range.RowCount;
        }

        int maxRow = range.Start.Row - 1;
        foreach (CellAddress addr in sheetCells.Keys)
        {
            if (addr.Row >= range.Start.Row && addr.Row <= range.End.Row &&
                addr.Column >= range.Start.Column && addr.Column <= range.End.Column &&
                addr.Row > maxRow)
            {
                maxRow = addr.Row;
            }
        }

        return maxRow - range.Start.Row + 1;
    }

    private static int GetEffectiveVectorLength(
        string sheetName,
        CellRange range,
        bool isVertical,
        ExcelFormulaEvaluator evaluator)
    {
        if (isVertical)
        {
            return GetEffectiveRowCount(sheetName, range, evaluator);
        }

        Dictionary<CellAddress, ParsedCell> sheetCells = evaluator.GetSheetCells(sheetName);
        if (range.ColumnCount <= sheetCells.Count)
        {
            return range.ColumnCount;
        }

        int maxCol = range.Start.Column - 1;
        foreach (CellAddress addr in sheetCells.Keys)
        {
            if (addr.Row == range.Start.Row &&
                addr.Column >= range.Start.Column && addr.Column <= range.End.Column &&
                addr.Column > maxCol)
            {
                maxCol = addr.Column;
            }
        }

        return maxCol - range.Start.Column + 1;
    }

    internal static bool TryResolvePositiveInt(
        FormulaFunctionArg arg,
        ExcelFormulaEvaluator evaluator,
        int depth,
        out int value)
    {
        FormulaValue? raw = FormulaFunctions.ResolveSingleValue(arg, evaluator, depth);
        if (raw.HasValue && raw.Value.TryGetNumber(out double num) && num >= 1.0 && num <= int.MaxValue)
        {
            value = (int)Math.Truncate(num);
            return value >= 1;
        }

        value = 0;
        return false;
    }
}
