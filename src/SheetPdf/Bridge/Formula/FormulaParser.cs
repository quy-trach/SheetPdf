using System.Globalization;

namespace SheetPdf.Bridge;

/// <summary>
/// Recursive-descent parser for Excel formula token streams.
/// Handles Excel operator precedence (comparison, <c>&amp;</c> concatenation, arithmetic, power, unary),
/// typed cell/range references, lazy short-circuiting for <c>IF</c>/<c>IFERROR</c>,
/// and delegates standard worksheet function calls to <see cref="FormulaFunctions"/>.
/// </summary>
internal sealed class FormulaParser
{
    private readonly ExcelFormulaEvaluator _evaluator;
    private readonly string _currentSheet;
    private readonly List<FormulaToken> _tokens;
    private readonly int _depth;
    private int _pos;

    public FormulaParser(ExcelFormulaEvaluator evaluator, string currentSheet, List<FormulaToken> tokens, int depth)
    {
        _evaluator = evaluator;
        _currentSheet = currentSheet;
        _tokens = tokens;
        _depth = depth;
    }

    public bool IsAtEnd => _pos >= _tokens.Count;

    public FormulaValue? ParseExpression() => ParseComparison();

    private FormulaToken? Peek(int offset = 0) =>
        _pos + offset < _tokens.Count ? _tokens[_pos + offset] : null;

    private FormulaToken Consume() => _tokens[_pos++];

    private FormulaValue? ParseComparison()
    {
        FormulaValue? left = ParseConcatenation();
        if (!left.HasValue)
        {
            return null;
        }

        while (Peek() is { } tok && tok.Kind is FormulaTokenKind.Equal or FormulaTokenKind.NotEqual or FormulaTokenKind.Less or FormulaTokenKind.LessOrEqual or FormulaTokenKind.Greater or FormulaTokenKind.GreaterOrEqual)
        {
            Consume();
            FormulaValue? right = ParseConcatenation();
            if (!right.HasValue)
            {
                return null;
            }

            int cmp = CompareValues(left.Value, right.Value);
            bool matched = tok.Kind switch
            {
                FormulaTokenKind.Equal => cmp == 0,
                FormulaTokenKind.NotEqual => cmp != 0,
                FormulaTokenKind.Less => cmp < 0,
                FormulaTokenKind.LessOrEqual => cmp <= 0,
                FormulaTokenKind.Greater => cmp > 0,
                FormulaTokenKind.GreaterOrEqual => cmp >= 0,
                _ => false
            };

            left = FormulaValue.FromBoolean(matched);
        }

        return left;
    }

    private FormulaValue? ParseConcatenation()
    {
        // In Excel precedence, '&' binds tighter than comparisons (=, <>) and looser than + / -.
        FormulaValue? left = ParseAdditive();
        if (!left.HasValue)
        {
            return null;
        }

        while (Peek()?.Kind == FormulaTokenKind.Ampersand)
        {
            Consume();
            FormulaValue? right = ParseAdditive();
            if (!right.HasValue)
            {
                return null;
            }

            left = FormulaValue.FromText(left.Value.AsText() + right.Value.AsText());
        }

        return left;
    }

    private FormulaValue? ParseAdditive()
    {
        FormulaValue? left = ParseMultiplicative();
        if (!left.HasValue)
        {
            return null;
        }

        while (Peek() is { } tok && tok.Kind is FormulaTokenKind.Plus or FormulaTokenKind.Minus)
        {
            Consume();
            FormulaValue? right = ParseMultiplicative();
            if (!right.HasValue ||
                !left.Value.TryGetNumber(out double leftNum) ||
                !right.Value.TryGetNumber(out double rightNum))
            {
                return null;
            }

            double result = tok.Kind == FormulaTokenKind.Plus ? leftNum + rightNum : leftNum - rightNum;
            left = FormulaValue.FromNumber(result);
        }

        return left;
    }

    private FormulaValue? ParseMultiplicative()
    {
        FormulaValue? left = ParsePower();
        if (!left.HasValue)
        {
            return null;
        }

        while (Peek() is { } tok && tok.Kind is FormulaTokenKind.Multiply or FormulaTokenKind.Divide)
        {
            Consume();
            FormulaValue? right = ParsePower();
            if (!right.HasValue ||
                !left.Value.TryGetNumber(out double leftNum) ||
                !right.Value.TryGetNumber(out double rightNum))
            {
                return null;
            }

            if (tok.Kind == FormulaTokenKind.Divide)
            {
                if (Math.Abs(rightNum) < 1e-15)
                {
                    return null;
                }

                left = FormulaValue.FromNumber(leftNum / rightNum);
            }
            else
            {
                left = FormulaValue.FromNumber(leftNum * rightNum);
            }
        }

        return left;
    }

    private FormulaValue? ParsePower()
    {
        FormulaValue? left = ParseUnary();
        if (!left.HasValue)
        {
            return null;
        }

        if (Peek()?.Kind == FormulaTokenKind.Power)
        {
            Consume();
            FormulaValue? right = ParsePower();
            if (!right.HasValue ||
                !left.Value.TryGetNumber(out double leftNum) ||
                !right.Value.TryGetNumber(out double rightNum))
            {
                return null;
            }

            double powered = Math.Pow(leftNum, rightNum);
            return double.IsFinite(powered) ? FormulaValue.FromNumber(powered) : null;
        }

        return left;
    }

    private FormulaValue? ParseUnary()
    {
        if (Peek()?.Kind == FormulaTokenKind.Plus)
        {
            Consume();
            FormulaValue? operand = ParseUnary();
            return operand is { } v && v.TryGetNumber(out double num)
                ? FormulaValue.FromNumber(num)
                : null;
        }

        if (Peek()?.Kind == FormulaTokenKind.Minus)
        {
            Consume();
            FormulaValue? operand = ParseUnary();
            return operand is { } v && v.TryGetNumber(out double num)
                ? FormulaValue.FromNumber(-num)
                : null;
        }

        FormulaValue? primary = ParsePrimary();
        if (!primary.HasValue)
        {
            return null;
        }

        while (Peek()?.Kind == FormulaTokenKind.Percent)
        {
            Consume();
            if (!primary.Value.TryGetNumber(out double num))
            {
                return null;
            }

            primary = FormulaValue.FromNumber(num / 100.0);
        }

        return primary;
    }

    private FormulaValue? ParsePrimary()
    {
        FormulaToken? tok = Peek();
        if (tok is null)
        {
            return null;
        }

        if (tok.Kind == FormulaTokenKind.Number)
        {
            Consume();
            return double.TryParse(tok.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out double num)
                ? FormulaValue.FromNumber(num)
                : null;
        }

        if (tok.Kind == FormulaTokenKind.StringLiteral)
        {
            Consume();
            return FormulaValue.FromText(tok.Text);
        }

        if (tok.Kind == FormulaTokenKind.LParen)
        {
            Consume();
            FormulaValue? inner = ParseExpression();
            if (Peek()?.Kind != FormulaTokenKind.RParen)
            {
                return null;
            }

            Consume();
            return inner;
        }

        // Cross-sheet reference: 'Sheet Name'!A1 or Sheet1!A1
        if ((tok.Kind == FormulaTokenKind.QuotedSheetName || tok.Kind == FormulaTokenKind.Identifier) &&
            Peek(1)?.Kind == FormulaTokenKind.Bang)
        {
            string targetSheet = Consume().Text;
            Consume(); // '!'
            if (Peek()?.Kind == FormulaTokenKind.Identifier &&
                CellAddress.TryParse(Peek()!.Text, out CellAddress crossAddr))
            {
                Consume();
                return _evaluator.GetCellValueForScalarRef(targetSheet, new CellAddress(crossAddr.Row, crossAddr.Column), _depth);
            }

            return null;
        }

        if (tok.Kind == FormulaTokenKind.Identifier)
        {
            // Function call: NAME(...)
            if (Peek(1)?.Kind == FormulaTokenKind.LParen)
            {
                string funcName = Consume().Text;
                Consume(); // '('
                return EvaluateFunctionCall(funcName);
            }

            if (string.Equals(tok.Text, "TRUE", StringComparison.OrdinalIgnoreCase))
            {
                Consume();
                return FormulaValue.FromBoolean(true);
            }

            if (string.Equals(tok.Text, "FALSE", StringComparison.OrdinalIgnoreCase))
            {
                Consume();
                return FormulaValue.FromBoolean(false);
            }

            if (CellAddress.TryParse(tok.Text, out CellAddress addr))
            {
                Consume();
                return _evaluator.GetCellValueForScalarRef(_currentSheet, new CellAddress(addr.Row, addr.Column), _depth);
            }
        }

        return null;
    }

    private FormulaValue? EvaluateFunctionCall(string rawName)
    {
        // Newer Excel functions saved in OOXML may carry an "_xlfn." prefix.
        string name = rawName.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase)
            ? rawName[6..].ToUpperInvariant()
            : rawName.ToUpperInvariant();

        // IF and IFERROR stay in the parser because they must skip unevaluated branches lazily
        // (e.g., IF(A1=0, 0, 10/A1) must not trigger divide-by-zero on the unused branch).
        if (name == "IF")
        {
            return EvaluateIf();
        }

        if (name == "IFERROR")
        {
            return EvaluateIfError();
        }

        List<FormulaFunctionArg> args = [];
        if (Peek()?.Kind != FormulaTokenKind.RParen)
        {
            while (true)
            {
                FormulaFunctionArg? arg = ParseFunctionArgument();
                if (arg is null)
                {
                    return null;
                }

                args.Add(arg);

                if (Peek()?.Kind == FormulaTokenKind.Comma)
                {
                    Consume();
                    continue;
                }

                break;
            }
        }

        if (Peek()?.Kind != FormulaTokenKind.RParen)
        {
            return null;
        }

        Consume(); // ')'
        return FormulaFunctions.Evaluate(name, args, _evaluator, _depth);
    }

    private FormulaValue? EvaluateIf()
    {
        FormulaValue? condition = ParseExpression();
        if (!condition.HasValue || !condition.Value.TryGetBool(out bool isTrue) || Peek()?.Kind != FormulaTokenKind.Comma)
        {
            return null;
        }

        Consume(); // ','

        if (isTrue)
        {
            FormulaValue? trueVal = ParseExpression();
            if (Peek()?.Kind == FormulaTokenKind.Comma)
            {
                Consume();
                SkipBalancedArgument();
            }

            if (Peek()?.Kind != FormulaTokenKind.RParen)
            {
                return null;
            }

            Consume();
            return trueVal;
        }

        SkipBalancedArgument();
        // Excel's 2-argument IF(cond, val_if_true) evaluates to FALSE when cond is false.
        FormulaValue? falseVal = FormulaValue.FromBoolean(false);
        if (Peek()?.Kind == FormulaTokenKind.Comma)
        {
            Consume();
            falseVal = ParseExpression();
        }

        if (Peek()?.Kind != FormulaTokenKind.RParen)
        {
            return null;
        }

        Consume();
        return falseVal;
    }

    private FormulaValue? EvaluateIfError()
    {
        int startPos = _pos;
        FormulaValue? primary = ParseExpression();
        if (primary.HasValue && Peek()?.Kind == FormulaTokenKind.Comma)
        {
            Consume();
            SkipBalancedArgument();
            if (Peek()?.Kind != FormulaTokenKind.RParen)
            {
                return null;
            }

            Consume();
            return primary.Value;
        }

        // Rewind and skip the failed first argument so the fallback branch evaluates cleanly.
        _pos = startPos;
        SkipBalancedArgument();
        if (Peek()?.Kind != FormulaTokenKind.Comma)
        {
            return null;
        }

        Consume();
        FormulaValue? fallback = ParseExpression();
        if (Peek()?.Kind != FormulaTokenKind.RParen)
        {
            return null;
        }

        Consume();
        return fallback;
    }

    private static int CompareValues(FormulaValue left, FormulaValue right)
    {
        if (left.Kind == FormulaValueKind.Empty && right.Kind == FormulaValueKind.Empty)
        {
            return 0;
        }

        // In Excel, a blank cell coerces to match the other operand's type (0, "", or FALSE).
        if (left.Kind == FormulaValueKind.Empty)
        {
            left = right.Kind switch
            {
                FormulaValueKind.Number => FormulaValue.FromNumber(0.0),
                FormulaValueKind.Text => FormulaValue.FromText(string.Empty),
                FormulaValueKind.Boolean => FormulaValue.FromBoolean(false),
                _ => left
            };
        }
        else if (right.Kind == FormulaValueKind.Empty)
        {
            right = left.Kind switch
            {
                FormulaValueKind.Number => FormulaValue.FromNumber(0.0),
                FormulaValueKind.Text => FormulaValue.FromText(string.Empty),
                FormulaValueKind.Boolean => FormulaValue.FromBoolean(false),
                _ => right
            };
        }

        if (left.Kind == right.Kind)
        {
            const double eps = 1e-12;
            return left.Kind switch
            {
                FormulaValueKind.Number => Math.Abs(left.NumberValue - right.NumberValue) <= eps
                    ? 0
                    : (left.NumberValue < right.NumberValue ? -1 : 1),
                // Excel text comparisons are case-insensitive.
                FormulaValueKind.Text => string.Compare(left.TextValue, right.TextValue, StringComparison.OrdinalIgnoreCase),
                FormulaValueKind.Boolean => left.BoolValue.CompareTo(right.BoolValue),
                _ => 0
            };
        }

        // Excel cross-type ordering: Number < Text < Boolean.
        return GetTypeOrderRank(left.Kind).CompareTo(GetTypeOrderRank(right.Kind));
    }

    private static int GetTypeOrderRank(FormulaValueKind kind) => kind switch
    {
        FormulaValueKind.Number => 1,
        FormulaValueKind.Text => 2,
        FormulaValueKind.Boolean => 3,
        _ => 0
    };

    private void SkipBalancedArgument()
    {
        int depth = 0;
        while (!IsAtEnd)
        {
            FormulaTokenKind kind = Peek()!.Kind;
            if (kind == FormulaTokenKind.LParen)
            {
                depth++;
                Consume();
            }
            else if (kind == FormulaTokenKind.RParen)
            {
                if (depth == 0)
                {
                    return;
                }

                depth--;
                Consume();
            }
            else if (kind == FormulaTokenKind.Comma && depth == 0)
            {
                return;
            }
            else
            {
                Consume();
            }
        }
    }

    private FormulaFunctionArg? ParseFunctionArgument()
    {
        // Check for cell range (optional Sheet! prefix): A1:B5 or 'Sheet 1'!A1:B5
        int saved = _pos;
        if (TryParseRangeReference(out string rangeSheet, out CellRange range))
        {
            if (Peek()?.Kind is FormulaTokenKind.Comma or FormulaTokenKind.RParen)
            {
                return FormulaFunctionArg.FromRange(rangeSheet, range);
            }
        }

        _pos = saved;

        // Preserve single-cell references as 1x1 ranges so COUNT/COUNTA keep Excel's empty/text rules.
        if (TryParseSingleCellReference(out string cellSheet, out CellAddress cellAddr))
        {
            if (Peek()?.Kind is FormulaTokenKind.Comma or FormulaTokenKind.RParen)
            {
                return FormulaFunctionArg.FromRange(cellSheet, new CellRange(cellAddr, cellAddr));
            }
        }

        _pos = saved;

        FormulaValue? value = ParseExpression();
        return value.HasValue ? FormulaFunctionArg.FromValue(value.Value) : null;
    }

    private bool TryParseRangeReference(out string sheetName, out CellRange range)
    {
        sheetName = _currentSheet;
        range = default;

        int saved = _pos;
        if ((Peek()?.Kind == FormulaTokenKind.QuotedSheetName || Peek()?.Kind == FormulaTokenKind.Identifier) &&
            Peek(1)?.Kind == FormulaTokenKind.Bang)
        {
            sheetName = Consume().Text;
            Consume(); // '!'
        }

        if (Peek()?.Kind != FormulaTokenKind.Identifier ||
            Peek(1)?.Kind != FormulaTokenKind.Colon ||
            Peek(2)?.Kind != FormulaTokenKind.Identifier)
        {
            _pos = saved;
            return false;
        }

        string startText = Peek()!.Text;
        string endText = Peek(2)!.Text;

        if (CellAddress.TryParse(startText, out CellAddress start) &&
            CellAddress.TryParse(endText, out CellAddress end))
        {
            Consume();
            Consume(); // ':'
            Consume();
            range = new CellRange(
                new CellAddress(start.Row, start.Column),
                new CellAddress(end.Row, end.Column));
            return true;
        }

        if (TryParseWholeColumnToken(startText, out int startCol) &&
            TryParseWholeColumnToken(endText, out int endCol))
        {
            Consume();
            Consume(); // ':'
            Consume();
            range = new CellRange(
                new CellAddress(1, startCol),
                new CellAddress(CellAddress.MaxRow, endCol));
            return true;
        }

        _pos = saved;
        return false;
    }

    private static bool TryParseWholeColumnToken(string text, out int column)
    {
        ReadOnlySpan<char> span = text.AsSpan();
        if (span.Length > 0 && span[0] == '$')
        {
            span = span[1..];
        }

        return CellAddress.TryColumnNameToIndex(span, out column);
    }

    private bool TryParseSingleCellReference(out string sheetName, out CellAddress address)
    {
        sheetName = _currentSheet;
        address = default;

        int saved = _pos;
        if ((Peek()?.Kind == FormulaTokenKind.QuotedSheetName || Peek()?.Kind == FormulaTokenKind.Identifier) &&
            Peek(1)?.Kind == FormulaTokenKind.Bang)
        {
            sheetName = Consume().Text;
            Consume(); // '!'
        }

        if (Peek()?.Kind == FormulaTokenKind.Identifier && CellAddress.TryParse(Peek()!.Text, out CellAddress parsed))
        {
            Consume();
            address = new CellAddress(parsed.Row, parsed.Column);
            return true;
        }

        _pos = saved;
        return false;
    }
}
