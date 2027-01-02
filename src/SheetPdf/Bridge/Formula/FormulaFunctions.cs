using SheetPdf.OpenXml;

namespace SheetPdf.Bridge;

internal sealed class FormulaFunctionArg
{
    private FormulaFunctionArg(bool isRange, string? sheetName, CellRange range, double? scalarValue, string? stringValue)
    {
        IsRange = isRange;
        SheetName = sheetName;
        Range = range;
        ScalarValue = scalarValue;
        StringValue = stringValue;
    }

    public bool IsRange { get; }
    public string? SheetName { get; }
    public CellRange Range { get; }
    public double? ScalarValue { get; }
    public string? StringValue { get; }

    public static FormulaFunctionArg FromRange(string sheetName, CellRange range) =>
        new(true, sheetName, range, null, null);

    public static FormulaFunctionArg FromScalar(double value) =>
        new(false, null, default, value, null);

    public static FormulaFunctionArg FromString(string text) =>
        new(false, null, default, null, text);
}

/// <summary>
/// Built-in eager Excel worksheet functions invoked by <see cref="FormulaParser"/>.
/// </summary>
internal static class FormulaFunctions
{
    private enum RoundMode
    {
        Nearest,
        Up,
        Down
    }

    public static double? Evaluate(
        string normalizedName,
        List<FormulaFunctionArg> args,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        return normalizedName switch
        {
            "SUM" => EvalSum(args, evaluator, depth),
            "COUNT" => EvalCount(args, evaluator, depth),
            "COUNTA" => EvalCountA(args, evaluator, depth),
            "AVERAGE" => EvalAverage(args, evaluator, depth),
            "MIN" => EvalMin(args, evaluator, depth),
            "MAX" => EvalMax(args, evaluator, depth),
            "PRODUCT" => EvalProduct(args, evaluator, depth),
            "SUBTOTAL" => EvalSubtotal(args, evaluator, depth),
            "ROUND" => EvalRound(args, RoundMode.Nearest, evaluator, depth),
            "ROUNDUP" => EvalRound(args, RoundMode.Up, evaluator, depth),
            "ROUNDDOWN" => EvalRound(args, RoundMode.Down, evaluator, depth),
            "ABS" => args.Count == 1 && ResolveSingleNumericArg(args[0], evaluator, depth) is { } absVal ? Math.Abs(absVal) : null,
            "INT" => args.Count == 1 && ResolveSingleNumericArg(args[0], evaluator, depth) is { } intVal ? Math.Floor(intVal) : null,
            "MOD" => EvalMod(args, evaluator, depth),
            _ => null
        };
    }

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
            else if (arg.ScalarValue.HasValue || arg.StringValue is not null)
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

    private static double? ResolveSingleNumericArg(
        FormulaFunctionArg arg,
        ExcelFormulaEvaluator evaluator,
        int depth)
    {
        if (arg.ScalarValue.HasValue)
        {
            return arg.ScalarValue.Value;
        }

        if (arg.IsRange && arg.Range.Start == arg.Range.End)
        {
            return evaluator.GetCellNumericForScalarRef(arg.SheetName!, arg.Range.Start, depth);
        }

        return null;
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
            else if (arg.ScalarValue.HasValue)
            {
                yield return arg.ScalarValue.Value;
            }
        }
    }
}
