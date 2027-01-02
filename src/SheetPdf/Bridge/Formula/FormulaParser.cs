using System.Globalization;

namespace SheetPdf.Bridge;

/// <summary>
/// Recursive-descent parser for Excel formula token streams.
/// Handles operator precedence, cell/range references, lazy short-circuiting for <c>IF</c>/<c>IFERROR</c>,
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

    public double? ParseExpression() => ParseComparison();

    private FormulaToken? Peek(int offset = 0) =>
        _pos + offset < _tokens.Count ? _tokens[_pos + offset] : null;

    private FormulaToken Consume() => _tokens[_pos++];

    private double? ParseComparison()
    {
        double? left = ParseAdditive();
        if (!left.HasValue)
        {
            return null;
        }

        while (Peek() is { } tok && tok.Kind is FormulaTokenKind.Equal or FormulaTokenKind.NotEqual or FormulaTokenKind.Less or FormulaTokenKind.LessOrEqual or FormulaTokenKind.Greater or FormulaTokenKind.GreaterOrEqual)
        {
            Consume();
            double? right = ParseAdditive();
            if (!right.HasValue)
            {
                return null;
            }

            // Small tolerance avoids floating-point representation drift (e.g., 0.1 + 0.2 = 0.3).
            const double eps = 1e-12;
            bool matched = tok.Kind switch
            {
                FormulaTokenKind.Equal => Math.Abs(left.Value - right.Value) <= eps,
                FormulaTokenKind.NotEqual => Math.Abs(left.Value - right.Value) > eps,
                FormulaTokenKind.Less => left.Value < right.Value - eps,
                FormulaTokenKind.LessOrEqual => left.Value <= right.Value + eps,
                FormulaTokenKind.Greater => left.Value > right.Value + eps,
                FormulaTokenKind.GreaterOrEqual => left.Value >= right.Value - eps,
                _ => false
            };

            left = matched ? 1.0 : 0.0;
        }

        return left;
    }

    private double? ParseAdditive()
    {
        double? left = ParseMultiplicative();
        if (!left.HasValue)
        {
            return null;
        }

        while (Peek() is { } tok && tok.Kind is FormulaTokenKind.Plus or FormulaTokenKind.Minus)
        {
            Consume();
            double? right = ParseMultiplicative();
            if (!right.HasValue)
            {
                return null;
            }

            left = tok.Kind == FormulaTokenKind.Plus ? left.Value + right.Value : left.Value - right.Value;
        }

        return left;
    }

    private double? ParseMultiplicative()
    {
        double? left = ParsePower();
        if (!left.HasValue)
        {
            return null;
        }

        while (Peek() is { } tok && tok.Kind is FormulaTokenKind.Multiply or FormulaTokenKind.Divide)
        {
            Consume();
            double? right = ParsePower();
            if (!right.HasValue)
            {
                return null;
            }

            if (tok.Kind == FormulaTokenKind.Divide)
            {
                if (Math.Abs(right.Value) < 1e-15)
                {
                    return null;
                }

                left = left.Value / right.Value;
            }
            else
            {
                left = left.Value * right.Value;
            }
        }

        return left;
    }

    private double? ParsePower()
    {
        double? left = ParseUnary();
        if (!left.HasValue)
        {
            return null;
        }

        if (Peek()?.Kind == FormulaTokenKind.Power)
        {
            Consume();
            double? right = ParsePower();
            if (!right.HasValue)
            {
                return null;
            }

            double powered = Math.Pow(left.Value, right.Value);
            return double.IsFinite(powered) ? powered : null;
        }

        return left;
    }

    private double? ParseUnary()
    {
        if (Peek()?.Kind == FormulaTokenKind.Plus)
        {
            Consume();
            return ParseUnary();
        }

        if (Peek()?.Kind == FormulaTokenKind.Minus)
        {
            Consume();
            double? operand = ParseUnary();
            return operand.HasValue ? -operand.Value : null;
        }

        double? primary = ParsePrimary();
        if (!primary.HasValue)
        {
            return null;
        }

        while (Peek()?.Kind == FormulaTokenKind.Percent)
        {
            Consume();
            primary = primary.Value / 100.0;
        }

        return primary;
    }

    private double? ParsePrimary()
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
                ? num
                : null;
        }

        if (tok.Kind == FormulaTokenKind.LParen)
        {
            Consume();
            double? inner = ParseExpression();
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
                return _evaluator.GetCellNumericForScalarRef(targetSheet, new CellAddress(crossAddr.Row, crossAddr.Column), _depth);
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
                return 1.0;
            }

            if (string.Equals(tok.Text, "FALSE", StringComparison.OrdinalIgnoreCase))
            {
                Consume();
                return 0.0;
            }

            if (CellAddress.TryParse(tok.Text, out CellAddress addr))
            {
                Consume();
                return _evaluator.GetCellNumericForScalarRef(_currentSheet, new CellAddress(addr.Row, addr.Column), _depth);
            }
        }

        return null;
    }

    private double? EvaluateFunctionCall(string rawName)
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

    private double? EvaluateIf()
    {
        double? condition = ParseExpression();
        if (!condition.HasValue || Peek()?.Kind != FormulaTokenKind.Comma)
        {
            return null;
        }

        Consume(); // ','
        bool isTrue = Math.Abs(condition.Value) > 1e-15;

        if (isTrue)
        {
            double? trueVal = ParseExpression();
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
        double? falseVal = 0.0;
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

    private double? EvaluateIfError()
    {
        int startPos = _pos;
        double? primary = ParseExpression();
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
        double? fallback = ParseExpression();
        if (Peek()?.Kind != FormulaTokenKind.RParen)
        {
            return null;
        }

        Consume();
        return fallback;
    }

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

        if (Peek()?.Kind == FormulaTokenKind.StringLiteral &&
            Peek(1)?.Kind is FormulaTokenKind.Comma or FormulaTokenKind.RParen)
        {
            string text = Consume().Text;
            return FormulaFunctionArg.FromString(text);
        }

        double? scalar = ParseExpression();
        return scalar.HasValue ? FormulaFunctionArg.FromScalar(scalar.Value) : null;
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

        if (Peek()?.Kind != FormulaTokenKind.Identifier || !CellAddress.TryParse(Peek()!.Text, out CellAddress start))
        {
            _pos = saved;
            return false;
        }

        Consume();
        if (Peek()?.Kind != FormulaTokenKind.Colon)
        {
            _pos = saved;
            return false;
        }

        Consume(); // ':'
        if (Peek()?.Kind != FormulaTokenKind.Identifier || !CellAddress.TryParse(Peek()!.Text, out CellAddress end))
        {
            _pos = saved;
            return false;
        }

        Consume();
        range = new CellRange(
            new CellAddress(start.Row, start.Column),
            new CellAddress(end.Row, end.Column));
        return true;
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
