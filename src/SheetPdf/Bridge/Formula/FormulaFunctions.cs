using System.Text;
using SheetPdf.OpenXml;

namespace SheetPdf.Bridge;

internal sealed class FormulaFunctionArg
{
    private FormulaFunctionArg(bool isRange, string? sheetName, CellRange range, FormulaValue? scalarValue)
    {
        IsRange = isRange;
        SheetName = sheetName;
        Range = range;
        ScalarValue = scalarValue;
    }

    public bool IsRange { get; }
    public string? SheetName { get; }
    public CellRange Range { get; }
    public FormulaValue? ScalarValue { get; }

    public static FormulaFunctionArg FromRange(string sheetName, CellRange range) =>
        new(true, sheetName, range, null);

    public static FormulaFunctionArg FromValue(FormulaValue value) =>
        new(false, null, default, value);
}

/// <summary>
/// Built-in eager Excel worksheet functions invoked by <see cref="FormulaParser"/>.
/// Covers core aggregates, math/rounding, boolean logic (<c>AND</c>, <c>OR</c>, <c>NOT</c>),
/// and everyday text helpers (<c>LEN</c>, <c>LEFT</c>, <c>RIGHT</c>, <c>MID</c>, <c>TRIM</c>,
/// <c>UPPER</c>, <c>LOWER</c>, <c>CONCAT</c>/<c>CONCATENATE</c>).
/// </summary>
internal static class FormulaFunctions
{
    private enum RoundMode
    {
        Nearest,
        Up,
        Down
    }

    public static FormulaValue? Evaluate(
        string normalizedName,
        List<FormulaFunctionArg> args,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        return normalizedName switch
        {
            "SUM" => ToNumberValue(EvalSum(args, evaluator, depth)),
            "COUNT" => ToNumberValue(EvalCount(args, evaluator, depth)),
            "COUNTA" => ToNumberValue(EvalCountA(args, evaluator, depth)),
            "AVERAGE" => ToNumberValue(EvalAverage(args, evaluator, depth)),
            "MIN" => ToNumberValue(EvalMin(args, evaluator, depth)),
            "MAX" => ToNumberValue(EvalMax(args, evaluator, depth)),
            "PRODUCT" => ToNumberValue(EvalProduct(args, evaluator, depth)),
            "SUBTOTAL" => ToNumberValue(EvalSubtotal(args, evaluator, depth)),
            "ROUND" => ToNumberValue(EvalRound(args, RoundMode.Nearest, evaluator, depth)),
            "ROUNDUP" => ToNumberValue(EvalRound(args, RoundMode.Up, evaluator, depth)),
            "ROUNDDOWN" => ToNumberValue(EvalRound(args, RoundMode.Down, evaluator, depth)),
            "ABS" => args.Count == 1 && ResolveSingleNumericArg(args[0], evaluator, depth) is { } absVal
                ? ToNumberValue(Math.Abs(absVal))
                : null,
            "INT" => args.Count == 1 && ResolveSingleNumericArg(args[0], evaluator, depth) is { } intVal
                ? ToNumberValue(Math.Floor(intVal))
                : null,
            "MOD" => ToNumberValue(EvalMod(args, evaluator, depth)),
            "AND" => EvalLogicalAggregate(args, requireAll: true, evaluator, depth),
            "OR" => EvalLogicalAggregate(args, requireAll: false, evaluator, depth),
            "NOT" => EvalNot(args, evaluator, depth),
            "LEN" => EvalLen(args, evaluator, depth),
            "LEFT" => EvalLeftOrRight(args, fromRight: false, evaluator, depth),
            "RIGHT" => EvalLeftOrRight(args, fromRight: true, evaluator, depth),
            "MID" => EvalMid(args, evaluator, depth),
            "TRIM" => EvalTrim(args, evaluator, depth),
            "UPPER" => EvalCaseTransform(args, upper: true, evaluator, depth),
            "LOWER" => EvalCaseTransform(args, upper: false, evaluator, depth),
            "CONCAT" => EvalConcat(args, allowMultiCellRange: true, evaluator, depth),
            "CONCATENATE" => EvalConcat(args, allowMultiCellRange: false, evaluator, depth),
            "COUNTIF" => FormulaConditionalFunctions.EvalCountIf(args, evaluator, depth),
            "SUMIF" => FormulaConditionalFunctions.EvalSumIf(args, evaluator, depth),
            "COUNTIFS" => FormulaConditionalFunctions.EvalCountIfs(args, evaluator, depth),
            "SUMIFS" => FormulaConditionalFunctions.EvalSumIfs(args, evaluator, depth),
            "INDEX" => FormulaLookupFunctions.EvalIndex(args, evaluator, depth),
            "MATCH" => FormulaLookupFunctions.EvalMatch(args, evaluator, depth),
            "VLOOKUP" => FormulaLookupFunctions.EvalVLookup(args, evaluator, depth),
            _ => null
        };
    }

    private static FormulaValue? ToNumberValue(double? number) =>
        number.HasValue && double.IsFinite(number.Value)
            ? FormulaValue.FromNumber(number.Value)
            : null;

    private static double EvalSum(List<FormulaFunctionArg> args, ExcelFormulaEvaluator evaluator, int depth)
    {
        double sum = 0.0;
        foreach (double v in EnumerateNumericValues(args, evaluator, depth))
        {
            sum += v;
        }

        return sum;
    }

    private static double EvalCount(List<FormulaFunctionArg> args, ExcelFormulaEvaluator evaluator, int depth)
    {
        int count = 0;
        foreach (double _ in EnumerateNumericValues(args, evaluator, depth))
        {
            count++;
        }

        return count;
    }

    private static double EvalCountA(List<FormulaFunctionArg> args, ExcelFormulaEvaluator evaluator, int depth)
    {
        int count = 0;
        foreach (FormulaFunctionArg arg in args)
        {
            if (arg.IsRange)
            {
                long cellSpan = (long)arg.Range.RowCount * arg.Range.ColumnCount;
                Dictionary<CellAddress, ParsedCell> sheetCells = evaluator.GetSheetCells(arg.SheetName!);

                // Iterate populated sheet keys when the range covers more cells than exist on the sheet.
                if (cellSpan > sheetCells.Count)
                {
                    foreach (CellAddress addr in sheetCells.Keys)
                    {
                        if (addr.Row >= arg.Range.Start.Row && addr.Row <= arg.Range.End.Row &&
                            addr.Column >= arg.Range.Start.Column && addr.Column <= arg.Range.End.Column &&
                            evaluator.IsCellNonEmpty(arg.SheetName!, addr, depth))
                        {
                            count++;
                        }
                    }
                }
                else
                {
                    for (int r = arg.Range.Start.Row; r <= arg.Range.End.Row; r++)
                    {
                        for (int c = arg.Range.Start.Column; c <= arg.Range.End.Column; c++)
                        {
                            if (evaluator.IsCellNonEmpty(arg.SheetName!, new CellAddress(r, c), depth))
                            {
                                count++;
                            }
                        }
                    }
                }
            }
            else if (arg.ScalarValue is { Kind: not FormulaValueKind.Empty })
            {
                count++;
            }
        }

        return count;
    }

    private static double? EvalAverage(List<FormulaFunctionArg> args, ExcelFormulaEvaluator evaluator, int depth)
    {
        double sum = 0.0;
        int count = 0;
        foreach (double v in EnumerateNumericValues(args, evaluator, depth))
        {
            sum += v;
            count++;
        }

        return count > 0 ? sum / count : null;
    }

    private static double EvalMin(List<FormulaFunctionArg> args, ExcelFormulaEvaluator evaluator, int depth)
    {
        double? min = null;
        foreach (double v in EnumerateNumericValues(args, evaluator, depth))
        {
            if (!min.HasValue || v < min.Value)
            {
                min = v;
            }
        }

        return min ?? 0.0;
    }

    private static double EvalMax(List<FormulaFunctionArg> args, ExcelFormulaEvaluator evaluator, int depth)
    {
        double? max = null;
        foreach (double v in EnumerateNumericValues(args, evaluator, depth))
        {
            if (!max.HasValue || v > max.Value)
            {
                max = v;
            }
        }

        return max ?? 0.0;
    }

    private static double EvalProduct(List<FormulaFunctionArg> args, ExcelFormulaEvaluator evaluator, int depth)
    {
        double product = 1.0;
        bool any = false;
        foreach (double v in EnumerateNumericValues(args, evaluator, depth))
        {
            product *= v;
            any = true;
        }

        return any ? product : 0.0;
    }

    private static double? EvalSubtotal(List<FormulaFunctionArg> args, ExcelFormulaEvaluator evaluator, int depth)
    {
        if (args.Count < 2)
        {
            return null;
        }

        double? codeVal = ResolveSingleNumericArg(args[0], evaluator, depth);
        if (!codeVal.HasValue)
        {
            return null;
        }

        int funcCode = (int)Math.Truncate(codeVal.Value);
        if (funcCode > 100)
        {
            funcCode -= 100;
        }

        List<FormulaFunctionArg> dataArgs = args.GetRange(1, args.Count - 1);
        return funcCode switch
        {
            1 => EvalAverage(dataArgs, evaluator, depth),
            2 => EvalCount(dataArgs, evaluator, depth),
            3 => EvalCountA(dataArgs, evaluator, depth),
            4 => EvalMax(dataArgs, evaluator, depth),
            5 => EvalMin(dataArgs, evaluator, depth),
            6 => EvalProduct(dataArgs, evaluator, depth),
            9 => EvalSum(dataArgs, evaluator, depth),
            _ => null
        };
    }

    private static double? EvalRound(
        List<FormulaFunctionArg> args,
        RoundMode mode,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        if (args.Count != 2)
        {
            return null;
        }

        double? val = ResolveSingleNumericArg(args[0], evaluator, depth);
        double? digitsVal = ResolveSingleNumericArg(args[1], evaluator, depth);
        if (!val.HasValue || !digitsVal.HasValue)
        {
            return null;
        }

        int digits = (int)Math.Truncate(digitsVal.Value);
        double factor = Math.Pow(10.0, digits);
        if (!double.IsFinite(factor) || factor == 0.0)
        {
            return null;
        }

        double scaled = val.Value * factor;
        double rounded = mode switch
        {
            RoundMode.Nearest => Math.Round(scaled, 0, MidpointRounding.AwayFromZero),
            RoundMode.Up => scaled >= 0.0 ? Math.Ceiling(scaled) : Math.Floor(scaled),
            RoundMode.Down => Math.Truncate(scaled),
            _ => scaled
        };

        return rounded / factor;
    }

    private static double? EvalMod(List<FormulaFunctionArg> args, ExcelFormulaEvaluator evaluator, int depth)
    {
        if (args.Count != 2)
        {
            return null;
        }

        double? num = ResolveSingleNumericArg(args[0], evaluator, depth);
        double? div = ResolveSingleNumericArg(args[1], evaluator, depth);
        if (!num.HasValue || !div.HasValue || Math.Abs(div.Value) < 1e-15)
        {
            return null;
        }

        // Excel MOD(n, d) = n - d * FLOOR(n / d)
        return num.Value - (div.Value * Math.Floor(num.Value / div.Value));
    }

    private static FormulaValue? EvalLogicalAggregate(
        List<FormulaFunctionArg> args,
        bool requireAll,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        if (args.Count == 0)
        {
            return null;
        }

        bool anyLogical = false;
        bool result = requireAll;

        foreach (FormulaFunctionArg arg in args)
        {
            if (arg.IsRange)
            {
                // In Excel, AND/OR over a range ignore empty and text cells, evaluating only numbers and booleans.
                foreach (CellAddress addr in EnumeratePopulatedRangeCells(arg, evaluator, preserveRowMajorOrder: false))
                {
                    FormulaValue? cellVal = evaluator.GetCellValueForScalarRef(arg.SheetName!, addr, depth);
                    if (!cellVal.HasValue)
                    {
                        return null;
                    }

                    if (cellVal.Value.Kind is FormulaValueKind.Empty or FormulaValueKind.Text)
                    {
                        continue;
                    }

                    if (!cellVal.Value.TryGetBool(out bool cellFlag))
                    {
                        return null;
                    }

                    anyLogical = true;
                    result = requireAll ? (result && cellFlag) : (result || cellFlag);
                }
            }
            else if (arg.ScalarValue is { } scalar)
            {
                if (!scalar.TryGetBool(out bool flag))
                {
                    return null;
                }

                anyLogical = true;
                result = requireAll ? (result && flag) : (result || flag);
            }
            else
            {
                return null;
            }
        }

        return anyLogical ? FormulaValue.FromBoolean(result) : null;
    }

    private static FormulaValue? EvalNot(List<FormulaFunctionArg> args, ExcelFormulaEvaluator evaluator, int depth)
    {
        if (args.Count != 1)
        {
            return null;
        }

        FormulaValue? value = ResolveSingleValue(args[0], evaluator, depth);
        return value is { } v && v.TryGetBool(out bool flag)
            ? FormulaValue.FromBoolean(!flag)
            : null;
    }

    private static FormulaValue? EvalLen(List<FormulaFunctionArg> args, ExcelFormulaEvaluator evaluator, int depth)
    {
        if (args.Count != 1)
        {
            return null;
        }

        FormulaValue? value = ResolveSingleValue(args[0], evaluator, depth);
        return value.HasValue
            ? FormulaValue.FromNumber(value.Value.AsText().Length)
            : null;
    }

    private static FormulaValue? EvalLeftOrRight(
        List<FormulaFunctionArg> args,
        bool fromRight,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        if (args.Count is < 1 or > 2)
        {
            return null;
        }

        FormulaValue? textVal = ResolveSingleValue(args[0], evaluator, depth);
        if (!textVal.HasValue)
        {
            return null;
        }

        int count = 1;
        if (args.Count == 2)
        {
            double? countNum = ResolveSingleNumericArg(args[1], evaluator, depth);
            if (!countNum.HasValue)
            {
                return null;
            }

            count = (int)Math.Truncate(countNum.Value);
            if (count < 0)
            {
                return null;
            }
        }

        string text = textVal.Value.AsText();
        if (count == 0)
        {
            return FormulaValue.FromText(string.Empty);
        }

        if (count >= text.Length)
        {
            return FormulaValue.FromText(text);
        }

        string sliced = fromRight ? text[^count..] : text[..count];
        return FormulaValue.FromText(sliced);
    }

    private static FormulaValue? EvalMid(List<FormulaFunctionArg> args, ExcelFormulaEvaluator evaluator, int depth)
    {
        if (args.Count != 3)
        {
            return null;
        }

        FormulaValue? textVal = ResolveSingleValue(args[0], evaluator, depth);
        double? startNum = ResolveSingleNumericArg(args[1], evaluator, depth);
        double? countNum = ResolveSingleNumericArg(args[2], evaluator, depth);
        if (!textVal.HasValue || !startNum.HasValue || !countNum.HasValue)
        {
            return null;
        }

        // Excel MID uses 1-based start_num; start_num < 1 or num_chars < 0 produces #VALUE!.
        int startOneBased = (int)Math.Truncate(startNum.Value);
        int count = (int)Math.Truncate(countNum.Value);
        if (startOneBased < 1 || count < 0)
        {
            return null;
        }

        string text = textVal.Value.AsText();
        int startIndex = startOneBased - 1;
        if (startIndex >= text.Length || count == 0)
        {
            return FormulaValue.FromText(string.Empty);
        }

        int length = Math.Min(count, text.Length - startIndex);
        return FormulaValue.FromText(text.Substring(startIndex, length));
    }

    private static FormulaValue? EvalTrim(List<FormulaFunctionArg> args, ExcelFormulaEvaluator evaluator, int depth)
    {
        if (args.Count != 1)
        {
            return null;
        }

        FormulaValue? value = ResolveSingleValue(args[0], evaluator, depth);
        if (!value.HasValue)
        {
            return null;
        }

        // Excel TRIM removes leading/trailing ASCII spaces (0x20) AND collapses internal runs to one space.
        string input = value.Value.AsText();
        StringBuilder sb = new(input.Length);
        bool pendingSpace = false;

        foreach (char ch in input)
        {
            if (ch == ' ')
            {
                if (sb.Length > 0)
                {
                    pendingSpace = true;
                }
            }
            else
            {
                if (pendingSpace)
                {
                    sb.Append(' ');
                    pendingSpace = false;
                }

                sb.Append(ch);
            }
        }

        return FormulaValue.FromText(sb.ToString());
    }

    private static FormulaValue? EvalCaseTransform(
        List<FormulaFunctionArg> args,
        bool upper,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        if (args.Count != 1)
        {
            return null;
        }

        FormulaValue? value = ResolveSingleValue(args[0], evaluator, depth);
        if (!value.HasValue)
        {
            return null;
        }

        string text = value.Value.AsText();
        return FormulaValue.FromText(upper ? text.ToUpperInvariant() : text.ToLowerInvariant());
    }

    private static FormulaValue? EvalConcat(
        List<FormulaFunctionArg> args,
        bool allowMultiCellRange,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        if (args.Count == 0)
        {
            return null;
        }

        StringBuilder sb = new();
        foreach (FormulaFunctionArg arg in args)
        {
            if (arg.IsRange)
            {
                if (!allowMultiCellRange && arg.Range.Start != arg.Range.End)
                {
                    return null;
                }

                foreach (CellAddress addr in EnumeratePopulatedRangeCells(arg, evaluator, preserveRowMajorOrder: true))
                {
                    FormulaValue? cellVal = evaluator.GetCellValueForScalarRef(arg.SheetName!, addr, depth);
                    if (!cellVal.HasValue)
                    {
                        return null;
                    }

                    sb.Append(cellVal.Value.AsText());
                }
            }
            else if (arg.ScalarValue is { } scalar)
            {
                sb.Append(scalar.AsText());
            }
            else
            {
                return null;
            }
        }

        return FormulaValue.FromText(sb.ToString());
    }

    internal static FormulaValue? ResolveSingleValue(
        FormulaFunctionArg arg,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        if (arg.ScalarValue is { } scalar)
        {
            return scalar;
        }

        if (arg.IsRange && arg.Range.Start == arg.Range.End)
        {
            return evaluator.GetCellValueForScalarRef(arg.SheetName!, arg.Range.Start, depth);
        }

        return null;
    }

    private static double? ResolveSingleNumericArg(
        FormulaFunctionArg arg,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        FormulaValue? value = ResolveSingleValue(arg, evaluator, depth);
        return value is { } evaluated && evaluated.TryGetNumber(out double number)
            ? number
            : null;
    }

    private static IEnumerable<CellAddress> EnumeratePopulatedRangeCells(
        FormulaFunctionArg arg,
        ExcelFormulaEvaluator evaluator,
        bool preserveRowMajorOrder)
    {
        long cellSpan = (long)arg.Range.RowCount * arg.Range.ColumnCount;
        Dictionary<CellAddress, ParsedCell> sheetCells = evaluator.GetSheetCells(arg.SheetName!);

        if (cellSpan > sheetCells.Count)
        {
            // Avoid million-cell loops on whole-column ranges such as AND(A1:A1048576) or CONCAT(A1:A1048576).
            List<CellAddress> populated = [];
            foreach (CellAddress addr in sheetCells.Keys)
            {
                if (addr.Row >= arg.Range.Start.Row && addr.Row <= arg.Range.End.Row &&
                    addr.Column >= arg.Range.Start.Column && addr.Column <= arg.Range.End.Column)
                {
                    populated.Add(addr);
                }
            }

            if (preserveRowMajorOrder)
            {
                populated.Sort(static (a, b) =>
                {
                    int rowCmp = a.Row.CompareTo(b.Row);
                    return rowCmp != 0 ? rowCmp : a.Column.CompareTo(b.Column);
                });
            }

            foreach (CellAddress addr in populated)
            {
                yield return addr;
            }

            yield break;
        }

        for (int r = arg.Range.Start.Row; r <= arg.Range.End.Row; r++)
        {
            for (int c = arg.Range.Start.Column; c <= arg.Range.End.Column; c++)
            {
                yield return new CellAddress(r, c);
            }
        }
    }

    private static IEnumerable<double> EnumerateNumericValues(
        List<FormulaFunctionArg> args,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        foreach (FormulaFunctionArg arg in args)
        {
            if (arg.IsRange)
            {
                long cellSpan = (long)arg.Range.RowCount * arg.Range.ColumnCount;
                Dictionary<CellAddress, ParsedCell> sheetCells = evaluator.GetSheetCells(arg.SheetName!);

                if (cellSpan > sheetCells.Count)
                {
                    // Sparse iteration prevents million-iteration stalls on huge ranges such as SUM(F2:F1048576).
                    foreach (CellAddress addr in sheetCells.Keys)
                    {
                        if (addr.Row >= arg.Range.Start.Row && addr.Row <= arg.Range.End.Row &&
                            addr.Column >= arg.Range.Start.Column && addr.Column <= arg.Range.End.Column)
                        {
                            double? val = evaluator.TryGetCellNumericForAggregate(arg.SheetName!, addr, depth);
                            if (val.HasValue)
                            {
                                yield return val.Value;
                            }
                        }
                    }
                }
                else
                {
                    for (int r = arg.Range.Start.Row; r <= arg.Range.End.Row; r++)
                    {
                        for (int c = arg.Range.Start.Column; c <= arg.Range.End.Column; c++)
                        {
                            double? val = evaluator.TryGetCellNumericForAggregate(arg.SheetName!, new CellAddress(r, c), depth);
                            if (val.HasValue)
                            {
                                yield return val.Value;
                            }
                        }
                    }
                }
            }
            else if (arg.ScalarValue is { Kind: FormulaValueKind.Number or FormulaValueKind.Boolean } scalar &&
                scalar.TryGetNumber(out double num))
            {
                yield return num;
            }
        }
    }
}
