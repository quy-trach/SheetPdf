using System.Globalization;
using SheetPdf.OpenXml;

namespace SheetPdf.Bridge;

/// <summary>
/// Lightweight in-memory Excel formula evaluator supporting core enterprise arithmetic and aggregate functions
/// (<c>SUM</c>, <c>COUNT</c>, <c>COUNTA</c>, <c>AVERAGE</c>, <c>MIN</c>, <c>MAX</c>, <c>ROUND</c>,
/// <c>ROUNDUP</c>, <c>ROUNDDOWN</c>, <c>ABS</c>, <c>INT</c>, <c>MOD</c>, <c>PRODUCT</c>, <c>IF</c>, <c>IFERROR</c>),
/// cell/range references, cross-sheet references, memoization, and circular-reference protection.
/// Out-of-scope formulas return <see langword="null"/> so rendering gracefully falls back to cached <c>&lt;v&gt;</c> values.
/// </summary>
internal sealed class ExcelFormulaEvaluator
{
    private const int MaxRecursionDepth = 128;

    private readonly WorkbookStructure _workbook;
    private readonly Dictionary<string, WorksheetDescriptor> _sheetsByName;
    private readonly Dictionary<string, Dictionary<CellAddress, ParsedCell>> _cellsBySheet = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<(string SheetName, CellAddress Address), double?> _cache = [];
    private readonly HashSet<(string SheetName, CellAddress Address)> _evaluating = [];

    public ExcelFormulaEvaluator(WorkbookStructure workbook)
    {
        ArgumentNullException.ThrowIfNull(workbook);
        _workbook = workbook;
        _sheetsByName = new Dictionary<string, WorksheetDescriptor>(StringComparer.OrdinalIgnoreCase);
        foreach (WorksheetDescriptor sheet in workbook.Worksheets)
        {
            _sheetsByName[sheet.Name] = sheet;
        }
    }

    public double? TryEvaluate(WorksheetDescriptor worksheet, CellAddress address)
    {
        ArgumentNullException.ThrowIfNull(worksheet);
        return EvaluateCell(worksheet.Name, address, depth: 0);
    }

    private double? EvaluateCell(string sheetName, CellAddress address, int depth)
    {
        if (depth > MaxRecursionDepth)
        {
            return null;
        }

        (string SheetName, CellAddress Address) key = (sheetName.ToUpperInvariant(), address);
        if (_cache.TryGetValue(key, out double? cached))
        {
            return cached;
        }

        if (!_evaluating.Add(key))
        {
            // Break circular reference cleanly without overflowing the call stack.
            return null;
        }

        try
        {
            Dictionary<CellAddress, ParsedCell> sheetCells = GetSheetCells(sheetName);
            if (!sheetCells.TryGetValue(address, out ParsedCell? cell))
            {
                _cache[key] = null;
                return null;
            }

            double? result;
            if (!string.IsNullOrWhiteSpace(cell.Formula))
            {
                result = EvaluateFormulaExpression(sheetName, cell.Formula, depth + 1);
                if (!result.HasValue && cell.NumericValue.HasValue && double.IsFinite(cell.NumericValue.Value))
                {
                    // Fallback to Excel's cached <v> for unsupported formulas (e.g., VLOOKUP/XLOOKUP).
                    result = cell.NumericValue.Value;
                }
            }
            else if (cell.Kind is OpenXmlCellKind.Number or OpenXmlCellKind.DateTime && cell.NumericValue.HasValue)
            {
                result = cell.NumericValue.Value;
            }
            else if (cell.Kind == OpenXmlCellKind.Boolean && cell.BooleanValue.HasValue)
            {
                result = cell.BooleanValue.Value ? 1.0 : 0.0;
            }
            else
            {
                result = null;
            }

            if (result.HasValue && !double.IsFinite(result.Value))
            {
                result = null;
            }

            _cache[key] = result;
            return result;
        }
        finally
        {
            _evaluating.Remove(key);
        }
    }

    private double? EvaluateFormulaExpression(string currentSheetName, string formula, int depth)
    {
        if (depth > MaxRecursionDepth || string.IsNullOrWhiteSpace(formula))
        {
            return null;
        }

        string trimmed = formula.Trim();
        if (trimmed.StartsWith('='))
        {
            trimmed = trimmed[1..].TrimStart();
        }

        if (trimmed.Length == 0)
        {
            return null;
        }

        List<FormulaToken>? tokens = Tokenize(trimmed);
        if (tokens is null || tokens.Count == 0)
        {
            return null;
        }

        Parser parser = new(this, currentSheetName, tokens, depth);
        double? value = parser.ParseExpression();
        if (!parser.IsAtEnd || !value.HasValue || !double.IsFinite(value.Value))
        {
            return null;
        }

        return value.Value;
    }

    private Dictionary<CellAddress, ParsedCell> GetSheetCells(string sheetName)
    {
        if (_cellsBySheet.TryGetValue(sheetName, out Dictionary<CellAddress, ParsedCell>? cells))
        {
            return cells;
        }

        if (!_sheetsByName.TryGetValue(sheetName, out WorksheetDescriptor? sheet))
        {
            cells = [];
            _cellsBySheet[sheetName] = cells;
            return cells;
        }

        cells = _workbook.ReadWorksheetCells(sheet);
        _cellsBySheet[sheetName] = cells;
        return cells;
    }

    private bool IsCellNonEmpty(string sheetName, CellAddress address, int depth)
    {
        Dictionary<CellAddress, ParsedCell> cells = GetSheetCells(sheetName);
        if (!cells.TryGetValue(address, out ParsedCell? cell))
        {
            return false;
        }

        if (!string.IsNullOrWhiteSpace(cell.Formula))
        {
            double? evaluated = EvaluateCell(sheetName, address, depth + 1);
            return evaluated.HasValue || !string.IsNullOrEmpty(cell.RawText);
        }

        return cell.Kind switch
        {
            OpenXmlCellKind.Empty => false,
            OpenXmlCellKind.Text => !string.IsNullOrEmpty(cell.RawText),
            _ => true
        };
    }

    private double? TryGetCellNumericForAggregate(string sheetName, CellAddress address, int depth)
    {
        Dictionary<CellAddress, ParsedCell> cells = GetSheetCells(sheetName);
        if (!cells.TryGetValue(address, out ParsedCell? cell))
        {
            return null;
        }

        if (!string.IsNullOrWhiteSpace(cell.Formula))
        {
            return EvaluateCell(sheetName, address, depth + 1);
        }

        return cell.Kind is OpenXmlCellKind.Number or OpenXmlCellKind.DateTime
            ? cell.NumericValue
            : null;
    }

    private double? GetCellNumericForScalarRef(string sheetName, CellAddress address, int depth)
    {
        Dictionary<CellAddress, ParsedCell> cells = GetSheetCells(sheetName);
        if (!cells.TryGetValue(address, out ParsedCell? cell) || cell.Kind == OpenXmlCellKind.Empty && string.IsNullOrWhiteSpace(cell.Formula))
        {
            // Blank cell evaluates to 0 in scalar Excel arithmetic (e.g., =A1*B1).
            return 0.0;
        }

        if (!string.IsNullOrWhiteSpace(cell.Formula))
        {
            return EvaluateCell(sheetName, address, depth + 1);
        }

        if (cell.Kind is OpenXmlCellKind.Number or OpenXmlCellKind.DateTime && cell.NumericValue.HasValue)
        {
            return cell.NumericValue.Value;
        }

        if (cell.Kind == OpenXmlCellKind.Boolean && cell.BooleanValue.HasValue)
        {
            return cell.BooleanValue.Value ? 1.0 : 0.0;
        }

        if (cell.Kind == OpenXmlCellKind.Text &&
            double.TryParse(cell.RawText.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double parsedTextNum))
        {
            return parsedTextNum;
        }

        return null;
    }

    private static List<FormulaToken>? Tokenize(string input)
    {
        List<FormulaToken> tokens = [];
        int i = 0;

        while (i < input.Length)
        {
            char ch = input[i];
            if (char.IsWhiteSpace(ch))
            {
                i++;
                continue;
            }

            if (ch == '"')
            {
                int start = i + 1;
                i++;
                while (i < input.Length)
                {
                    if (input[i] == '"')
                    {
                        if (i + 1 < input.Length && input[i + 1] == '"')
                        {
                            i += 2;
                            continue;
                        }

                        break;
                    }

                    i++;
                }

                if (i >= input.Length)
                {
                    return null;
                }

                string strVal = input[start..i].Replace("\"\"", "\"", StringComparison.Ordinal);
                tokens.Add(new FormulaToken(TokenKind.StringLiteral, strVal));
                i++;
                continue;
            }

            if (ch == '\'')
            {
                // Quoted sheet name prefix: 'Sheet Name'!A1
                int start = i + 1;
                i++;
                while (i < input.Length)
                {
                    if (input[i] == '\'')
                    {
                        if (i + 1 < input.Length && input[i + 1] == '\'')
                        {
                            i += 2;
                            continue;
                        }

                        break;
                    }

                    i++;
                }

                if (i >= input.Length)
                {
                    return null;
                }

                string sheetName = input[start..i].Replace("''", "'", StringComparison.Ordinal);
                tokens.Add(new FormulaToken(TokenKind.QuotedSheetName, sheetName));
                i++;
                continue;
            }

            if (char.IsDigit(ch) || (ch == '.' && i + 1 < input.Length && char.IsDigit(input[i + 1])))
            {
                int start = i;
                while (i < input.Length && (char.IsDigit(input[i]) || input[i] == '.'))
                {
                    i++;
                }

                if (i < input.Length && input[i] is 'E' or 'e')
                {
                    int expPos = i + 1;
                    if (expPos < input.Length && input[expPos] is '+' or '-')
                    {
                        expPos++;
                    }

                    if (expPos < input.Length && char.IsDigit(input[expPos]))
                    {
                        i = expPos;
                        while (i < input.Length && char.IsDigit(input[i]))
                        {
                            i++;
                        }
                    }
                }

                tokens.Add(new FormulaToken(TokenKind.Number, input[start..i]));
                continue;
            }

            if (ch == '<')
            {
                if (i + 1 < input.Length && input[i + 1] == '>')
                {
                    tokens.Add(new FormulaToken(TokenKind.NotEqual, "<>"));
                    i += 2;
                }
                else if (i + 1 < input.Length && input[i + 1] == '=')
                {
                    tokens.Add(new FormulaToken(TokenKind.LessOrEqual, "<="));
                    i += 2;
                }
                else
                {
                    tokens.Add(new FormulaToken(TokenKind.Less, "<"));
                    i++;
                }

                continue;
            }

            if (ch == '>')
            {
                if (i + 1 < input.Length && input[i + 1] == '=')
                {
                    tokens.Add(new FormulaToken(TokenKind.GreaterOrEqual, ">="));
                    i += 2;
                }
                else
                {
                    tokens.Add(new FormulaToken(TokenKind.Greater, ">"));
                    i++;
                }

                continue;
            }

            switch (ch)
            {
                case '+':
                    tokens.Add(new FormulaToken(TokenKind.Plus, "+"));
                    i++;
                    continue;
                case '-':
                    tokens.Add(new FormulaToken(TokenKind.Minus, "-"));
                    i++;
                    continue;
                case '*':
                    tokens.Add(new FormulaToken(TokenKind.Multiply, "*"));
                    i++;
                    continue;
                case '/':
                    tokens.Add(new FormulaToken(TokenKind.Divide, "/"));
                    i++;
                    continue;
                case '^':
                    tokens.Add(new FormulaToken(TokenKind.Power, "^"));
                    i++;
                    continue;
                case '%':
                    tokens.Add(new FormulaToken(TokenKind.Percent, "%"));
                    i++;
                    continue;
                case '=':
                    tokens.Add(new FormulaToken(TokenKind.Equal, "="));
                    i++;
                    continue;
                case '(':
                    tokens.Add(new FormulaToken(TokenKind.LParen, "("));
                    i++;
                    continue;
                case ')':
                    tokens.Add(new FormulaToken(TokenKind.RParen, ")"));
                    i++;
                    continue;
                case ',':
                    tokens.Add(new FormulaToken(TokenKind.Comma, ","));
                    i++;
                    continue;
                case ':':
                    tokens.Add(new FormulaToken(TokenKind.Colon, ":"));
                    i++;
                    continue;
                case '!':
                    tokens.Add(new FormulaToken(TokenKind.Bang, "!"));
                    i++;
                    continue;
            }

            if (char.IsLetter(ch) || ch is '$' or '_')
            {
                int start = i;
                while (i < input.Length && (char.IsLetterOrDigit(input[i]) || input[i] is '$' or '_' or '.'))
                {
                    i++;
                }

                tokens.Add(new FormulaToken(TokenKind.Identifier, input[start..i]));
                continue;
            }

            // Unsupported token character (e.g., '&' string concat or '#' error literal) -> gracefully abort evaluation.
            return null;
        }

        return tokens;
    }

    private sealed class Parser
    {
        private readonly ExcelFormulaEvaluator _evaluator;
        private readonly string _currentSheet;
        private readonly List<FormulaToken> _tokens;
        private readonly int _depth;
        private int _pos;

        public Parser(ExcelFormulaEvaluator evaluator, string currentSheet, List<FormulaToken> tokens, int depth)
        {
            _evaluator = evaluator;
            _currentSheet = currentSheet;
            _tokens = tokens;
            _depth = depth;
        }

        public bool IsAtEnd => _pos >= _tokens.Count;

        private FormulaToken? Peek(int offset = 0) =>
            _pos + offset < _tokens.Count ? _tokens[_pos + offset] : null;

        private FormulaToken Consume() => _tokens[_pos++];

        public double? ParseExpression() => ParseComparison();

        private double? ParseComparison()
        {
            double? left = ParseAdditive();
            if (!left.HasValue)
            {
                return null;
            }

            while (Peek() is { } tok && tok.Kind is TokenKind.Equal or TokenKind.NotEqual or TokenKind.Less or TokenKind.LessOrEqual or TokenKind.Greater or TokenKind.GreaterOrEqual)
            {
                Consume();
                double? right = ParseAdditive();
                if (!right.HasValue)
                {
                    return null;
                }

                const double eps = 1e-12;
                bool matched = tok.Kind switch
                {
                    TokenKind.Equal => Math.Abs(left.Value - right.Value) <= eps,
                    TokenKind.NotEqual => Math.Abs(left.Value - right.Value) > eps,
                    TokenKind.Less => left.Value < right.Value - eps,
                    TokenKind.LessOrEqual => left.Value <= right.Value + eps,
                    TokenKind.Greater => left.Value > right.Value + eps,
                    TokenKind.GreaterOrEqual => left.Value >= right.Value - eps,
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

            while (Peek() is { } tok && tok.Kind is TokenKind.Plus or TokenKind.Minus)
            {
                Consume();
                double? right = ParseMultiplicative();
                if (!right.HasValue)
                {
                    return null;
                }

                left = tok.Kind == TokenKind.Plus ? left.Value + right.Value : left.Value - right.Value;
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

            while (Peek() is { } tok && tok.Kind is TokenKind.Multiply or TokenKind.Divide)
            {
                Consume();
                double? right = ParsePower();
                if (!right.HasValue)
                {
                    return null;
                }

                if (tok.Kind == TokenKind.Divide)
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

            if (Peek()?.Kind == TokenKind.Power)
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
            if (Peek()?.Kind == TokenKind.Plus)
            {
                Consume();
                return ParseUnary();
            }

            if (Peek()?.Kind == TokenKind.Minus)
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

            while (Peek()?.Kind == TokenKind.Percent)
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

            if (tok.Kind == TokenKind.Number)
            {
                Consume();
                return double.TryParse(tok.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out double num)
                    ? num
                    : null;
            }

            if (tok.Kind == TokenKind.LParen)
            {
                Consume();
                double? inner = ParseExpression();
                if (Peek()?.Kind != TokenKind.RParen)
                {
                    return null;
                }

                Consume();
                return inner;
            }

            // Cross-sheet reference: 'Sheet Name'!A1 or Sheet1!A1
            if ((tok.Kind == TokenKind.QuotedSheetName || tok.Kind == TokenKind.Identifier) &&
                Peek(1)?.Kind == TokenKind.Bang)
            {
                string targetSheet = Consume().Text;
                Consume(); // '!'
                if (Peek()?.Kind == TokenKind.Identifier &&
                    CellAddress.TryParse(Peek()!.Text, out CellAddress crossAddr))
                {
                    Consume();
                    return _evaluator.GetCellNumericForScalarRef(targetSheet, new CellAddress(crossAddr.Row, crossAddr.Column), _depth);
                }

                return null;
            }

            if (tok.Kind == TokenKind.Identifier)
            {
                // Function call: NAME(...)
                if (Peek(1)?.Kind == TokenKind.LParen)
                {
                    string funcName = Consume().Text;
                    Consume(); // '('
                    return EvaluateFunctionCall(funcName);
                }

                // Boolean literals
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

                // Single cell reference on current sheet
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
            string name = rawName.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase)
                ? rawName[6..].ToUpperInvariant()
                : rawName.ToUpperInvariant();

            if (name == "IF")
            {
                return EvaluateIf();
            }

            if (name == "IFERROR")
            {
                return EvaluateIfError();
            }

            List<FunctionArg> args = [];
            if (Peek()?.Kind != TokenKind.RParen)
            {
                while (true)
                {
                    FunctionArg? arg = ParseFunctionArgument();
                    if (arg is null)
                    {
                        return null;
                    }

                    args.Add(arg);

                    if (Peek()?.Kind == TokenKind.Comma)
                    {
                        Consume();
                        continue;
                    }

                    break;
                }
            }

            if (Peek()?.Kind != TokenKind.RParen)
            {
                return null;
            }

            Consume(); // ')'

            return name switch
            {
                "SUM" => EvalSum(args),
                "COUNT" => EvalCount(args),
                "COUNTA" => EvalCountA(args),
                "AVERAGE" => EvalAverage(args),
                "MIN" => EvalMin(args),
                "MAX" => EvalMax(args),
                "PRODUCT" => EvalProduct(args),
                "SUBTOTAL" => EvalSubtotal(args),
                "ROUND" => EvalRound(args, RoundMode.Nearest),
                "ROUNDUP" => EvalRound(args, RoundMode.Up),
                "ROUNDDOWN" => EvalRound(args, RoundMode.Down),
                "ABS" => args.Count == 1 && ResolveSingleNumericArg(args[0]) is { } absVal ? Math.Abs(absVal) : null,
                "INT" => args.Count == 1 && ResolveSingleNumericArg(args[0]) is { } intVal ? Math.Floor(intVal) : null,
                "MOD" => EvalMod(args),
                _ => null
            };
        }

        private double? EvaluateIf()
        {
            double? condition = ParseExpression();
            if (!condition.HasValue || Peek()?.Kind != TokenKind.Comma)
            {
                return null;
            }

            Consume(); // ','
            bool isTrue = Math.Abs(condition.Value) > 1e-15;

            if (isTrue)
            {
                double? trueVal = ParseExpression();
                if (Peek()?.Kind == TokenKind.Comma)
                {
                    Consume();
                    SkipBalancedArgument();
                }

                if (Peek()?.Kind != TokenKind.RParen)
                {
                    return null;
                }

                Consume();
                return trueVal;
            }

            SkipBalancedArgument();
            double? falseVal = 0.0;
            if (Peek()?.Kind == TokenKind.Comma)
            {
                Consume();
                falseVal = ParseExpression();
            }

            if (Peek()?.Kind != TokenKind.RParen)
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
            if (primary.HasValue && Peek()?.Kind == TokenKind.Comma)
            {
                Consume();
                SkipBalancedArgument();
                if (Peek()?.Kind != TokenKind.RParen)
                {
                    return null;
                }

                Consume();
                return primary.Value;
            }

            // Rewind and skip failed first argument to evaluate the fallback argument cleanly.
            _pos = startPos;
            SkipBalancedArgument();
            if (Peek()?.Kind != TokenKind.Comma)
            {
                return null;
            }

            Consume();
            double? fallback = ParseExpression();
            if (Peek()?.Kind != TokenKind.RParen)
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
                TokenKind kind = Peek()!.Kind;
                if (kind == TokenKind.LParen)
                {
                    depth++;
                    Consume();
                }
                else if (kind == TokenKind.RParen)
                {
                    if (depth == 0)
                    {
                        return;
                    }

                    depth--;
                    Consume();
                }
                else if (kind == TokenKind.Comma && depth == 0)
                {
                    return;
                }
                else
                {
                    Consume();
                }
            }
        }

        private FunctionArg? ParseFunctionArgument()
        {
            // Check for cell range (optional Sheet! prefix): A1:B5 or 'Sheet 1'!A1:B5
            int saved = _pos;
            if (TryParseRangeReference(out string rangeSheet, out CellRange range))
            {
                if (Peek()?.Kind is TokenKind.Comma or TokenKind.RParen)
                {
                    return FunctionArg.FromRange(rangeSheet, range);
                }
            }

            _pos = saved;

            // Check for single cell reference passed directly as an aggregate argument (preserves empty/text semantics in COUNT/COUNTA)
            if (TryParseSingleCellReference(out string cellSheet, out CellAddress cellAddr))
            {
                if (Peek()?.Kind is TokenKind.Comma or TokenKind.RParen)
                {
                    return FunctionArg.FromRange(cellSheet, new CellRange(cellAddr, cellAddr));
                }
            }

            _pos = saved;

            if (Peek()?.Kind == TokenKind.StringLiteral && Peek(1)?.Kind is TokenKind.Comma or TokenKind.RParen)
            {
                string text = Consume().Text;
                return FunctionArg.FromString(text);
            }

            double? scalar = ParseExpression();
            return scalar.HasValue ? FunctionArg.FromScalar(scalar.Value) : null;
        }

        private bool TryParseRangeReference(out string sheetName, out CellRange range)
        {
            sheetName = _currentSheet;
            range = default;

            int saved = _pos;
            if ((Peek()?.Kind == TokenKind.QuotedSheetName || Peek()?.Kind == TokenKind.Identifier) &&
                Peek(1)?.Kind == TokenKind.Bang)
            {
                sheetName = Consume().Text;
                Consume(); // '!'
            }

            if (Peek()?.Kind != TokenKind.Identifier || !CellAddress.TryParse(Peek()!.Text, out CellAddress start))
            {
                _pos = saved;
                return false;
            }

            Consume();
            if (Peek()?.Kind != TokenKind.Colon)
            {
                _pos = saved;
                return false;
            }

            Consume(); // ':'
            if (Peek()?.Kind != TokenKind.Identifier || !CellAddress.TryParse(Peek()!.Text, out CellAddress end))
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
            if ((Peek()?.Kind == TokenKind.QuotedSheetName || Peek()?.Kind == TokenKind.Identifier) &&
                Peek(1)?.Kind == TokenKind.Bang)
            {
                sheetName = Consume().Text;
                Consume(); // '!'
            }

            if (Peek()?.Kind == TokenKind.Identifier && CellAddress.TryParse(Peek()!.Text, out CellAddress parsed))
            {
                Consume();
                address = new CellAddress(parsed.Row, parsed.Column);
                return true;
            }

            _pos = saved;
            return false;
        }

        private double EvalSum(List<FunctionArg> args)
        {
            double sum = 0.0;
            foreach (double v in EnumerateNumericValues(args))
            {
                sum += v;
            }

            return sum;
        }

        private double EvalCount(List<FunctionArg> args)
        {
            int count = 0;
            foreach (double _ in EnumerateNumericValues(args))
            {
                count++;
            }

            return count;
        }

        private double EvalCountA(List<FunctionArg> args)
        {
            int count = 0;
            foreach (FunctionArg arg in args)
            {
                if (arg.IsRange)
                {
                    long cellSpan = (long)arg.Range.RowCount * arg.Range.ColumnCount;
                    Dictionary<CellAddress, ParsedCell> sheetCells = _evaluator.GetSheetCells(arg.SheetName!);

                    if (cellSpan > sheetCells.Count)
                    {
                        foreach (CellAddress addr in sheetCells.Keys)
                        {
                            if (addr.Row >= arg.Range.Start.Row && addr.Row <= arg.Range.End.Row &&
                                addr.Column >= arg.Range.Start.Column && addr.Column <= arg.Range.End.Column &&
                                _evaluator.IsCellNonEmpty(arg.SheetName!, addr, _depth))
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
                                if (_evaluator.IsCellNonEmpty(arg.SheetName!, new CellAddress(r, c), _depth))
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

        private double? EvalAverage(List<FunctionArg> args)
        {
            double sum = 0.0;
            int count = 0;
            foreach (double v in EnumerateNumericValues(args))
            {
                sum += v;
                count++;
            }

            return count > 0 ? sum / count : null;
        }

        private double EvalMin(List<FunctionArg> args)
        {
            double? min = null;
            foreach (double v in EnumerateNumericValues(args))
            {
                if (!min.HasValue || v < min.Value)
                {
                    min = v;
                }
            }

            return min ?? 0.0;
        }

        private double EvalMax(List<FunctionArg> args)
        {
            double? max = null;
            foreach (double v in EnumerateNumericValues(args))
            {
                if (!max.HasValue || v > max.Value)
                {
                    max = v;
                }
            }

            return max ?? 0.0;
        }

        private double EvalProduct(List<FunctionArg> args)
        {
            double product = 1.0;
            bool any = false;
            foreach (double v in EnumerateNumericValues(args))
            {
                product *= v;
                any = true;
            }

            return any ? product : 0.0;
        }

        private double? EvalSubtotal(List<FunctionArg> args)
        {
            if (args.Count < 2)
            {
                return null;
            }

            double? codeVal = ResolveSingleNumericArg(args[0]);
            if (!codeVal.HasValue)
            {
                return null;
            }

            int funcCode = (int)Math.Truncate(codeVal.Value);
            if (funcCode > 100)
            {
                funcCode -= 100;
            }

            List<FunctionArg> dataArgs = args.GetRange(1, args.Count - 1);
            return funcCode switch
            {
                1 => EvalAverage(dataArgs),
                2 => EvalCount(dataArgs),
                3 => EvalCountA(dataArgs),
                4 => EvalMax(dataArgs),
                5 => EvalMin(dataArgs),
                6 => EvalProduct(dataArgs),
                9 => EvalSum(dataArgs),
                _ => null
            };
        }

        private double? EvalRound(List<FunctionArg> args, RoundMode mode)
        {
            if (args.Count != 2)
            {
                return null;
            }

            double? val = ResolveSingleNumericArg(args[0]);
            double? digitsVal = ResolveSingleNumericArg(args[1]);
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

        private double? EvalMod(List<FunctionArg> args)
        {
            if (args.Count != 2)
            {
                return null;
            }

            double? num = ResolveSingleNumericArg(args[0]);
            double? div = ResolveSingleNumericArg(args[1]);
            if (!num.HasValue || !div.HasValue || Math.Abs(div.Value) < 1e-15)
            {
                return null;
            }

            // Excel MOD(n, d) = n - d * FLOOR(n / d)
            return num.Value - (div.Value * Math.Floor(num.Value / div.Value));
        }

        private double? ResolveSingleNumericArg(FunctionArg arg)
        {
            if (arg.ScalarValue.HasValue)
            {
                return arg.ScalarValue.Value;
            }

            if (arg.IsRange && arg.Range.Start == arg.Range.End)
            {
                return _evaluator.GetCellNumericForScalarRef(arg.SheetName!, arg.Range.Start, _depth);
            }

            return null;
        }

        private IEnumerable<double> EnumerateNumericValues(List<FunctionArg> args)
        {
            foreach (FunctionArg arg in args)
            {
                if (arg.IsRange)
                {
                    long cellSpan = (long)arg.Range.RowCount * arg.Range.ColumnCount;
                    Dictionary<CellAddress, ParsedCell> sheetCells = _evaluator.GetSheetCells(arg.SheetName!);

                    if (cellSpan > sheetCells.Count)
                    {
                        // Sparse iteration prevents million-iteration stalls on huge ranges such as SUM(F2:F1048576).
                        foreach (CellAddress addr in sheetCells.Keys)
                        {
                            if (addr.Row >= arg.Range.Start.Row && addr.Row <= arg.Range.End.Row &&
                                addr.Column >= arg.Range.Start.Column && addr.Column <= arg.Range.End.Column)
                            {
                                double? val = _evaluator.TryGetCellNumericForAggregate(arg.SheetName!, addr, _depth);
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
                                double? val = _evaluator.TryGetCellNumericForAggregate(arg.SheetName!, new CellAddress(r, c), _depth);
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

    private enum RoundMode
    {
        Nearest,
        Up,
        Down
    }

    private enum TokenKind
    {
        Number,
        Identifier,
        QuotedSheetName,
        StringLiteral,
        Plus,
        Minus,
        Multiply,
        Divide,
        Power,
        Percent,
        Equal,
        NotEqual,
        Less,
        LessOrEqual,
        Greater,
        GreaterOrEqual,
        LParen,
        RParen,
        Comma,
        Colon,
        Bang
    }

    private sealed record FormulaToken(TokenKind Kind, string Text);

    private sealed class FunctionArg
    {
        private FunctionArg(bool isRange, string? sheetName, CellRange range, double? scalarValue, string? stringValue)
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

        public static FunctionArg FromRange(string sheetName, CellRange range) =>
            new(true, sheetName, range, null, null);

        public static FunctionArg FromScalar(double value) =>
            new(false, null, default, value, null);

        public static FunctionArg FromString(string text) =>
            new(false, null, default, null, text);
    }
}
