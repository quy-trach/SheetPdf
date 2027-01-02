namespace SheetPdf.Bridge;

internal enum FormulaTokenKind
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
    Ampersand,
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

internal sealed record FormulaToken(FormulaTokenKind Kind, string Text);

/// <summary>
/// Stateless tokenizer for Excel formula expressions.
/// Returns <see langword="null"/> when encountering unsupported syntax (such as <c>&amp;</c> or <c>#</c>)
/// so callers fall back cleanly to cached XML values.
/// </summary>
internal static class FormulaLexer
{
    public static List<FormulaToken>? Tokenize(string input)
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
                // Excel escapes literal quotes inside strings by doubling them ("").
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
                tokens.Add(new FormulaToken(FormulaTokenKind.StringLiteral, strVal));
                i++;
                continue;
            }

            if (ch == '\'')
            {
                // Quoted sheet name prefix: 'Sheet Name'!A1 (doubled '' represents a literal apostrophe).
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
                tokens.Add(new FormulaToken(FormulaTokenKind.QuotedSheetName, sheetName));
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

                tokens.Add(new FormulaToken(FormulaTokenKind.Number, input[start..i]));
                continue;
            }

            if (ch == '<')
            {
                if (i + 1 < input.Length && input[i + 1] == '>')
                {
                    tokens.Add(new FormulaToken(FormulaTokenKind.NotEqual, "<>"));
                    i += 2;
                }
                else if (i + 1 < input.Length && input[i + 1] == '=')
                {
                    tokens.Add(new FormulaToken(FormulaTokenKind.LessOrEqual, "<="));
                    i += 2;
                }
                else
                {
                    tokens.Add(new FormulaToken(FormulaTokenKind.Less, "<"));
                    i++;
                }

                continue;
            }

            if (ch == '>')
            {
                if (i + 1 < input.Length && input[i + 1] == '=')
                {
                    tokens.Add(new FormulaToken(FormulaTokenKind.GreaterOrEqual, ">="));
                    i += 2;
                }
                else
                {
                    tokens.Add(new FormulaToken(FormulaTokenKind.Greater, ">"));
                    i++;
                }

                continue;
            }

            switch (ch)
            {
                case '+':
                    tokens.Add(new FormulaToken(FormulaTokenKind.Plus, "+"));
                    i++;
                    continue;
                case '-':
                    tokens.Add(new FormulaToken(FormulaTokenKind.Minus, "-"));
                    i++;
                    continue;
                case '*':
                    tokens.Add(new FormulaToken(FormulaTokenKind.Multiply, "*"));
                    i++;
                    continue;
                case '/':
                    tokens.Add(new FormulaToken(FormulaTokenKind.Divide, "/"));
                    i++;
                    continue;
                case '^':
                    tokens.Add(new FormulaToken(FormulaTokenKind.Power, "^"));
                    i++;
                    continue;
                case '%':
                    tokens.Add(new FormulaToken(FormulaTokenKind.Percent, "%"));
                    i++;
                    continue;
                case '&':
                    tokens.Add(new FormulaToken(FormulaTokenKind.Ampersand, "&"));
                    i++;
                    continue;
                case '=':
                    tokens.Add(new FormulaToken(FormulaTokenKind.Equal, "="));
                    i++;
                    continue;
                case '(':
                    tokens.Add(new FormulaToken(FormulaTokenKind.LParen, "("));
                    i++;
                    continue;
                case ')':
                    tokens.Add(new FormulaToken(FormulaTokenKind.RParen, ")"));
                    i++;
                    continue;
                case ',':
                    tokens.Add(new FormulaToken(FormulaTokenKind.Comma, ","));
                    i++;
                    continue;
                case ':':
                    tokens.Add(new FormulaToken(FormulaTokenKind.Colon, ":"));
                    i++;
                    continue;
                case '!':
                    tokens.Add(new FormulaToken(FormulaTokenKind.Bang, "!"));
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

                tokens.Add(new FormulaToken(FormulaTokenKind.Identifier, input[start..i]));
                continue;
            }

            // Unsupported token character (e.g., '#' error literal) -> abort cleanly.
            return null;
        }

        return tokens;
    }
}
