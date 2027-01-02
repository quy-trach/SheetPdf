using System.Globalization;

namespace SheetPdf.Bridge;

/// <summary>
/// Pre-parsed Excel criteria matcher shared by conditional functions
/// (<c>COUNTIF</c>, <c>SUMIF</c>, <c>COUNTIFS</c>, <c>SUMIFS</c>).
/// Parsed once per function call so large range scans avoid repeated string parsing.
/// </summary>
internal readonly struct FormulaCriteria
{
    private enum CompareOp { Equal, NotEqual, Greater, GreaterOrEqual, Less, LessOrEqual }
    private enum TargetKind { Empty, Number, Boolean, Text }

    private const double Epsilon = 1e-12;

    private readonly CompareOp _op;
    private readonly TargetKind _kind;
    private readonly double _number;
    private readonly bool _flag;
    private readonly string _text;

    private FormulaCriteria(CompareOp op, TargetKind kind, double number, bool flag, string text)
    {
        _op = op;
        _kind = kind;
        _number = number;
        _flag = flag;
        _text = text;
    }

    public static FormulaCriteria Parse(FormulaValue criteria)
    {
        if (criteria.Kind == FormulaValueKind.Number)
        {
            return new FormulaCriteria(CompareOp.Equal, TargetKind.Number, criteria.NumberValue, false, string.Empty);
        }

        if (criteria.Kind == FormulaValueKind.Boolean)
        {
            return new FormulaCriteria(CompareOp.Equal, TargetKind.Boolean, 0.0, criteria.BoolValue, string.Empty);
        }

        if (criteria.Kind == FormulaValueKind.Empty)
        {
            // Excel treats an empty cell reference in criteria as numeric 0.
            return new FormulaCriteria(CompareOp.Equal, TargetKind.Number, 0.0, false, string.Empty);
        }

        (CompareOp op, string operand) = SplitOperator(criteria.TextValue);
        if (operand.Length == 0)
        {
            return new FormulaCriteria(op, TargetKind.Empty, 0.0, false, string.Empty);
        }

        if (TryParseFinite(operand, out double num))
        {
            return new FormulaCriteria(op, TargetKind.Number, num, false, string.Empty);
        }

        if ((op is CompareOp.Equal or CompareOp.NotEqual) && bool.TryParse(operand, out bool flag))
        {
            return new FormulaCriteria(op, TargetKind.Boolean, 0.0, flag, string.Empty);
        }

        return new FormulaCriteria(op, TargetKind.Text, 0.0, false, operand);
    }

    public bool Matches(FormulaValue cell)
    {
        return _kind switch
        {
            TargetKind.Empty => MatchEmpty(cell),
            TargetKind.Number => MatchNumber(cell),
            TargetKind.Boolean => MatchBoolean(cell),
            TargetKind.Text => MatchText(cell),
            _ => false
        };
    }

    private bool MatchEmpty(FormulaValue cell)
    {
        bool isBlank = cell.Kind == FormulaValueKind.Empty ||
                       (cell.Kind == FormulaValueKind.Text && cell.TextValue.Length == 0);
        return _op switch
        {
            CompareOp.Equal => isBlank,
            CompareOp.NotEqual => !isBlank,
            _ => false
        };
    }

    private bool MatchNumber(FormulaValue cell)
    {
        double value;
        if (cell.Kind == FormulaValueKind.Number && double.IsFinite(cell.NumberValue))
        {
            value = cell.NumberValue;
        }
        else if (_op is CompareOp.Equal or CompareOp.NotEqual &&
                 cell.Kind == FormulaValueKind.Text &&
                 TryParseFinite(cell.TextValue, out double parsed))
        {
            value = parsed;
        }
        else
        {
            return _op == CompareOp.NotEqual;
        }

        return _op switch
        {
            CompareOp.Equal => Math.Abs(value - _number) <= Epsilon,
            CompareOp.NotEqual => Math.Abs(value - _number) > Epsilon,
            CompareOp.Greater => value > _number + Epsilon,
            CompareOp.GreaterOrEqual => value >= _number - Epsilon,
            CompareOp.Less => value < _number - Epsilon,
            CompareOp.LessOrEqual => value <= _number + Epsilon,
            _ => false
        };
    }

    private bool MatchBoolean(FormulaValue cell)
    {
        bool isMatch = cell.Kind == FormulaValueKind.Boolean && cell.BoolValue == _flag;
        return _op == CompareOp.NotEqual ? !isMatch : isMatch;
    }

    private bool MatchText(FormulaValue cell)
    {
        if (_op is CompareOp.Equal or CompareOp.NotEqual)
        {
            bool isMatch = cell.Kind == FormulaValueKind.Text && MatchesWildcard(cell.TextValue, _text);
            return _op == CompareOp.NotEqual ? !isMatch : isMatch;
        }

        if (cell.Kind != FormulaValueKind.Text)
        {
            return false;
        }

        int cmp = string.Compare(cell.TextValue, _text, StringComparison.OrdinalIgnoreCase);
        return _op switch
        {
            CompareOp.Greater => cmp > 0,
            CompareOp.GreaterOrEqual => cmp >= 0,
            CompareOp.Less => cmp < 0,
            CompareOp.LessOrEqual => cmp <= 0,
            _ => false
        };
    }

    private static (CompareOp Op, string Operand) SplitOperator(string raw)
    {
        if (raw.StartsWith(">=", StringComparison.Ordinal)) { return (CompareOp.GreaterOrEqual, raw[2..]); }
        if (raw.StartsWith("<=", StringComparison.Ordinal)) { return (CompareOp.LessOrEqual, raw[2..]); }
        if (raw.StartsWith("<>", StringComparison.Ordinal)) { return (CompareOp.NotEqual, raw[2..]); }
        if (raw.StartsWith('>')) { return (CompareOp.Greater, raw[1..]); }
        if (raw.StartsWith('<')) { return (CompareOp.Less, raw[1..]); }
        if (raw.StartsWith('=')) { return (CompareOp.Equal, raw[1..]); }
        return (CompareOp.Equal, raw);
    }

    private static bool TryParseFinite(string text, out double value)
    {
        return double.TryParse(text.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out value) &&
               double.IsFinite(value);
    }

    // Iterative Excel wildcard matcher (* = any chars, ? = 1 char, ~ escapes *, ?, ~).
    internal static bool MatchesWildcard(ReadOnlySpan<char> text, ReadOnlySpan<char> pattern)
    {
        int ti = 0;
        int pi = 0;
        int starPi = -1;
        int starTi = 0;

        while (ti < text.Length)
        {
            if (pi < pattern.Length && pattern[pi] == '*')
            {
                starPi = pi++;
                starTi = ti;
            }
            else if (pi < pattern.Length && pattern[pi] == '?')
            {
                pi++;
                ti++;
            }
            else if (pi < pattern.Length)
            {
                int litPi = pattern[pi] == '~' && pi + 1 < pattern.Length ? pi + 1 : pi;
                if (char.ToUpperInvariant(pattern[litPi]) == char.ToUpperInvariant(text[ti]))
                {
                    pi = litPi + 1;
                    ti++;
                }
                else if (starPi != -1)
                {
                    pi = starPi + 1;
                    ti = ++starTi;
                }
                else
                {
                    return false;
                }
            }
            else if (starPi != -1)
            {
                pi = starPi + 1;
                ti = ++starTi;
            }
            else
            {
                return false;
            }
        }

        while (pi < pattern.Length && pattern[pi] == '*')
        {
            pi++;
        }

        return pi == pattern.Length;
    }
}
