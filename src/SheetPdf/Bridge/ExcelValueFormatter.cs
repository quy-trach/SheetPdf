using System.Globalization;
using System.Text;
using SheetPdf.OpenXml;

namespace SheetPdf.Bridge;

internal readonly record struct FormattedCellDisplay(string Text, PdfColor? ColorOverride);

/// <summary>
/// Formats Excel cell values (numbers, OADate serials, booleans, text, errors) into display strings
/// according to SpreadsheetML <c>numFmt</c> format codes.
/// </summary>
internal static class ExcelValueFormatter
{
    public static FormattedCellDisplay FormatCell(
        ParsedCell cell,
        ExcelCellStyle style,
        CultureInfo? culture = null)
    {
        ArgumentNullException.ThrowIfNull(cell);
        ArgumentNullException.ThrowIfNull(style);

        CultureInfo effectiveCulture = culture ?? CultureInfo.InvariantCulture;

        return cell.Kind switch
        {
            OpenXmlCellKind.Empty => new FormattedCellDisplay(string.Empty, null),
            OpenXmlCellKind.Error => new FormattedCellDisplay(cell.RawText, null),
            OpenXmlCellKind.Boolean => new FormattedCellDisplay(cell.BooleanValue == true ? "TRUE" : "FALSE", null),
            OpenXmlCellKind.Text => FormatText(cell.RawText, style.NumberFormatCode),
            OpenXmlCellKind.DateTime when cell.NumericValue.HasValue =>
                FormatNumeric(cell.NumericValue.Value, style.NumberFormatCode, isDateStyle: true, effectiveCulture),
            OpenXmlCellKind.Number when cell.NumericValue.HasValue =>
                FormatNumeric(cell.NumericValue.Value, style.NumberFormatCode, style.IsDateFormat, effectiveCulture),
            _ => new FormattedCellDisplay(cell.RawText, null)
        };
    }

    public static FormattedCellDisplay FormatNumeric(
        double value,
        string? formatCode,
        bool isDateStyle = false,
        CultureInfo? culture = null)
    {
        CultureInfo effectiveCulture = culture ?? CultureInfo.InvariantCulture;

        if (!double.IsFinite(value))
        {
            return new FormattedCellDisplay(value.ToString(effectiveCulture), null);
        }

        string code = string.IsNullOrWhiteSpace(formatCode) ? "General" : formatCode;
        List<string> sections = SplitSections(code);

        string selectedSection;
        bool useAbsoluteValue = false;

        if (TrySelectConditionalSection(sections, value, out string? condSection, out bool condNegated))
        {
            selectedSection = condSection!;
            useAbsoluteValue = condNegated;
        }
        else if (sections.Count == 1)
        {
            selectedSection = sections[0];
        }
        else if (sections.Count == 2)
        {
            if (value < 0.0)
            {
                selectedSection = sections[1];
                useAbsoluteValue = true;
            }
            else
            {
                selectedSection = sections[0];
            }
        }
        else
        {
            if (value > 0.0)
            {
                selectedSection = sections[0];
            }
            else if (value < 0.0)
            {
                selectedSection = sections[1];
                useAbsoluteValue = true;
            }
            else
            {
                selectedSection = sections[2];
            }
        }

        PdfColor? colorOverride = ExtractColorToken(selectedSection);
        string stripped = StripConditionAndColorTokens(selectedSection);

        if (string.IsNullOrWhiteSpace(stripped))
        {
            return new FormattedCellDisplay(string.Empty, colorOverride);
        }

        if (string.Equals(stripped.Trim(), "General", StringComparison.OrdinalIgnoreCase))
        {
            double displayVal = useAbsoluteValue ? Math.Abs(value) : value;
            return new FormattedCellDisplay(FormatGeneralNumber(displayVal, effectiveCulture), colorOverride);
        }

        if (ContainsUnquotedAt(stripped) && !ContainsNumericPlaceholder(stripped))
        {
            double displayVal = useAbsoluteValue ? Math.Abs(value) : value;
            string generalText = FormatGeneralNumber(displayVal, effectiveCulture);
            return new FormattedCellDisplay(RenderTextSection(stripped, generalText), colorOverride);
        }

        if ((isDateStyle || StyleSheetInfo.IsDateFormatCode(stripped)) && IsValidOaDate(value))
        {
            return new FormattedCellDisplay(FormatDateSerial(value, stripped, effectiveCulture), colorOverride);
        }

        double numberToFormat = useAbsoluteValue ? Math.Abs(value) : value;
        string formatted = FormatNumberSection(numberToFormat, stripped, effectiveCulture);
        return new FormattedCellDisplay(formatted, colorOverride);
    }

    public static FormattedCellDisplay FormatText(string text, string? formatCode)
    {
        string safeText = text ?? string.Empty;
        if (string.IsNullOrWhiteSpace(formatCode) ||
            string.Equals(formatCode.Trim(), "General", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(formatCode.Trim(), "@", StringComparison.Ordinal))
        {
            return new FormattedCellDisplay(safeText, null);
        }

        List<string> sections = SplitSections(formatCode);
        string? textSection = sections.Count >= 4
            ? sections[3]
            : sections.Count == 1 && ContainsUnquotedAt(sections[0])
                ? sections[0]
                : null;

        if (textSection is null)
        {
            return new FormattedCellDisplay(safeText, null);
        }

        PdfColor? colorOverride = ExtractColorToken(textSection);
        string stripped = StripConditionAndColorTokens(textSection);
        string rendered = RenderTextSection(stripped, safeText);
        return new FormattedCellDisplay(rendered, colorOverride);
    }

    private static string FormatGeneralNumber(double value, CultureInfo culture)
    {
        if (value == 0.0)
        {
            return "0";
        }

        double abs = Math.Abs(value);
        if (abs >= 1e11 || (abs > 0.0 && abs < 1e-4))
        {
            return value.ToString("0.#####E+00", culture);
        }

        // Match Excel General rounding to avoid IEEE-754 noise such as 19.990000000000002.
        string formatted = value.ToString("G11", culture);
        if (formatted.Contains('E', StringComparison.OrdinalIgnoreCase))
        {
            return value.ToString("0.##########", culture);
        }

        return formatted;
    }

    private static string FormatNumberSection(double value, string section, CultureInfo culture)
    {
        // Normalize Excel-specific formatting tokens into a .NET numeric format string.
        StringBuilder netFormat = new(section.Length + 8);
        bool hasNumericPlaceholder = false;
        bool inQuotes = false;

        for (int i = 0; i < section.Length; i++)
        {
            char ch = section[i];

            if (inQuotes)
            {
                if (ch == '"')
                {
                    inQuotes = false;
                }

                netFormat.Append(ch);
                continue;
            }

            if (ch == '"')
            {
                inQuotes = true;
                netFormat.Append(ch);
                continue;
            }

            if (ch == '\\')
            {
                if (i + 1 < section.Length)
                {
                    AppendEscapedLiteral(netFormat, section[i + 1]);
                    i++;
                }

                continue;
            }

            if (ch == '_')
            {
                // Excel spacing placeholder "_)" inserts width of the following character -> single space.
                if (i + 1 < section.Length)
                {
                    i++;
                }

                netFormat.Append("' '");
                continue;
            }

            if (ch == '*')
            {
                // Excel repeat-fill character "* " -> single space in fixed-text rendering.
                if (i + 1 < section.Length)
                {
                    i++;
                }

                netFormat.Append("' '");
                continue;
            }

            if (ch == '[')
            {
                int close = section.IndexOf(']', i + 1);
                if (close > i)
                {
                    string bracket = section[(i + 1)..close];
                    if (bracket.StartsWith('$'))
                    {
                        string currencySymbol = ExtractBracketCurrencySymbol(bracket);
                        if (currencySymbol.Length > 0)
                        {
                            AppendQuotedLiteral(netFormat, currencySymbol);
                        }
                    }

                    i = close;
                    continue;
                }
            }

            if (ch == '?')
            {
                hasNumericPlaceholder = true;
                netFormat.Append('#');
                continue;
            }

            if (ch is '0' or '#')
            {
                hasNumericPlaceholder = true;
                netFormat.Append(ch);
                continue;
            }

            if (ch is 'E' or 'e')
            {
                if (i + 1 < section.Length && section[i + 1] is '+' or '-')
                {
                    netFormat.Append(ch);
                }
                else
                {
                    AppendEscapedLiteral(netFormat, ch);
                }

                continue;
            }

            if (ch is '.' or ',' or '%' or '+' or '-')
            {
                netFormat.Append(ch);
                continue;
            }

            if (ch == '‰')
            {
                netFormat.Append(ch);
                continue;
            }

            // Literal characters such as currency symbols, parentheses, spaces, slashes.
            AppendEscapedLiteral(netFormat, ch);
        }

        if (!hasNumericPlaceholder)
        {
            // Literal-only section (e.g., zero section `"-"`, `"N/A"`, or `_(* "-"_)`).
            return RenderLiteralOnlySection(section);
        }

        string pattern = netFormat.ToString();
        try
        {
            // Normalize -0 to 0 before formatting so negative tiny numbers rounding to zero don't display "-0".
            double safeVal = Math.Abs(value) < 1e-15 ? 0.0 : value;
            string result = safeVal.ToString(pattern, culture);
            return result.Trim();
        }
        catch (FormatException)
        {
            return FormatGeneralNumber(value, culture);
        }
    }

    private static string FormatDateSerial(double serial, string section, CultureInfo culture)
    {
        DateTime dt = DateTime.FromOADate(serial);
        bool hasAmPm = section.Contains("AM/PM", StringComparison.OrdinalIgnoreCase) ||
                       section.Contains("A/P", StringComparison.OrdinalIgnoreCase);

        // Tokenize first so we can resolve ambiguous 'm'/'mm' (month vs minute) accurately.
        List<DateToken> tokens = TokenizeDateSection(section);
        ResolveMinuteTokens(tokens);

        bool hasFractionalSeconds = tokens.Any(t => !t.IsLiteral && t.Text.StartsWith('.'));
        if (!hasFractionalSeconds && dt.Millisecond >= 500)
        {
            // Match Excel's rounding to the nearest second when no fractional-second token is shown.
            dt = dt.AddMilliseconds(1000 - dt.Millisecond);
        }

        StringBuilder sb = new(section.Length + 8);
        foreach (DateToken token in tokens)
        {
            if (token.IsLiteral)
            {
                sb.Append(token.Text);
                continue;
            }

            string lower = token.Text.ToLowerInvariant();
            switch (lower)
            {
                case "yyyy":
                    sb.Append(dt.Year.ToString("0000", culture));
                    break;
                case "yy":
                case "y":
                    sb.Append((dt.Year % 100).ToString("00", culture));
                    break;
                case "mmmmm":
                {
                    string monthName = dt.ToString("MMMM", culture);
                    if (monthName.Length > 0)
                    {
                        sb.Append(monthName[0]);
                    }

                    break;
                }
                case "mmmm":
                    sb.Append(dt.ToString("MMMM", culture));
                    break;
                case "mmm":
                    sb.Append(dt.ToString("MMM", culture));
                    break;
                case "mm":
                    sb.Append(token.IsMinute
                        ? dt.Minute.ToString("00", culture)
                        : dt.Month.ToString("00", culture));
                    break;
                case "m":
                    sb.Append(token.IsMinute
                        ? dt.Minute.ToString(culture)
                        : dt.Month.ToString(culture));
                    break;
                case "dddd":
                    sb.Append(dt.ToString("dddd", culture));
                    break;
                case "ddd":
                    sb.Append(dt.ToString("ddd", culture));
                    break;
                case "dd":
                    sb.Append(dt.Day.ToString("00", culture));
                    break;
                case "d":
                    sb.Append(dt.Day.ToString(culture));
                    break;
                case "hh":
                {
                    int hour = hasAmPm ? To12Hour(dt.Hour) : dt.Hour;
                    sb.Append(hour.ToString("00", culture));
                    break;
                }
                case "h":
                {
                    int hour = hasAmPm ? To12Hour(dt.Hour) : dt.Hour;
                    sb.Append(hour.ToString(culture));
                    break;
                }
                case "ss":
                    sb.Append(dt.Second.ToString("00", culture));
                    break;
                case "s":
                    sb.Append(dt.Second.ToString(culture));
                    break;
                case "am/pm":
                    sb.Append(dt.Hour >= 12 ? "PM" : "AM");
                    break;
                case "a/p":
                    sb.Append(dt.Hour >= 12 ? "P" : "A");
                    break;
                case "[h]":
                case "[hh]":
                {
                    long totalHours = (long)Math.Floor(serial * 24.0 + 1e-9);
                    sb.Append(lower == "[hh]"
                        ? totalHours.ToString("00", culture)
                        : totalHours.ToString(culture));
                    break;
                }
                case "[m]":
                case "[mm]":
                {
                    long totalMinutes = (long)Math.Floor(serial * 1440.0 + 1e-9);
                    sb.Append(lower == "[mm]"
                        ? totalMinutes.ToString("00", culture)
                        : totalMinutes.ToString(culture));
                    break;
                }
                case "[s]":
                case "[ss]":
                {
                    long totalSeconds = (long)Math.Floor(serial * 86400.0 + 1e-9);
                    sb.Append(lower == "[ss]"
                        ? totalSeconds.ToString("00", culture)
                        : totalSeconds.ToString(culture));
                    break;
                }
                default:
                    if (lower.StartsWith('.'))
                    {
                        int fracDigits = Math.Clamp(lower.Length - 1, 1, 3);
                        int ms = dt.Millisecond;
                        string msStr = ms.ToString("000", culture);
                        sb.Append('.');
                        sb.Append(msStr.AsSpan(0, fracDigits));
                    }
                    else
                    {
                        sb.Append(token.Text);
                    }

                    break;
            }
        }

        return sb.ToString();
    }

    private static List<DateToken> TokenizeDateSection(string section)
    {
        List<DateToken> tokens = [];
        int i = 0;

        while (i < section.Length)
        {
            char ch = section[i];

            if (ch == '"')
            {
                int end = section.IndexOf('"', i + 1);
                if (end > i)
                {
                    tokens.Add(new DateToken(section[(i + 1)..end], IsLiteral: true));
                    i = end + 1;
                }
                else
                {
                    tokens.Add(new DateToken(section[(i + 1)..], IsLiteral: true));
                    break;
                }

                continue;
            }

            if (ch == '\\')
            {
                if (i + 1 < section.Length)
                {
                    tokens.Add(new DateToken(section[i + 1].ToString(), IsLiteral: true));
                    i += 2;
                }
                else
                {
                    i++;
                }

                continue;
            }

            if (ch is '_' or '*')
            {
                tokens.Add(new DateToken(" ", IsLiteral: true));
                i += i + 1 < section.Length ? 2 : 1;
                continue;
            }

            if (ch == '[')
            {
                int close = section.IndexOf(']', i + 1);
                if (close > i)
                {
                    string inner = section[(i + 1)..close];
                    string innerLower = inner.ToLowerInvariant();
                    if (innerLower is "h" or "hh" or "m" or "mm" or "s" or "ss")
                    {
                        tokens.Add(new DateToken(section[i..(close + 1)], IsLiteral: false));
                    }

                    i = close + 1;
                    continue;
                }
            }

            if (StartsWithIgnoreCase(section, i, "AM/PM"))
            {
                tokens.Add(new DateToken("AM/PM", IsLiteral: false));
                i += 5;
                continue;
            }

            if (StartsWithIgnoreCase(section, i, "A/P"))
            {
                tokens.Add(new DateToken("A/P", IsLiteral: false));
                i += 3;
                continue;
            }

            if (ch == '.' && i + 1 < section.Length && section[i + 1] == '0')
            {
                int end = i + 1;
                while (end < section.Length && section[end] == '0')
                {
                    end++;
                }

                tokens.Add(new DateToken(section[i..end], IsLiteral: false));
                i = end;
                continue;
            }

            char lower = char.ToLowerInvariant(ch);
            if (lower is 'y' or 'm' or 'd' or 'h' or 's')
            {
                int end = i + 1;
                while (end < section.Length && char.ToLowerInvariant(section[end]) == lower)
                {
                    end++;
                }

                tokens.Add(new DateToken(section[i..end], IsLiteral: false));
                i = end;
                continue;
            }

            tokens.Add(new DateToken(ch.ToString(), IsLiteral: true));
            i++;
        }

        return tokens;
    }

    private static void ResolveMinuteTokens(List<DateToken> tokens)
    {
        for (int i = 0; i < tokens.Count; i++)
        {
            if (tokens[i].IsLiteral)
            {
                continue;
            }

            string lower = tokens[i].Text.ToLowerInvariant();
            if (lower is not ("m" or "mm"))
            {
                continue;
            }

            // Look back to previous non-literal token for 'h'/'hh'/'[h]'/'[hh]'
            bool precededByHour = false;
            for (int prev = i - 1; prev >= 0; prev--)
            {
                if (tokens[prev].IsLiteral)
                {
                    continue;
                }

                string prevLower = tokens[prev].Text.ToLowerInvariant();
                precededByHour = prevLower is "h" or "hh" or "[h]" or "[hh]";
                break;
            }

            // Look ahead to next non-literal token for 's'/'ss'
            bool followedBySecond = false;
            for (int next = i + 1; next < tokens.Count; next++)
            {
                if (tokens[next].IsLiteral)
                {
                    continue;
                }

                string nextLower = tokens[next].Text.ToLowerInvariant();
                followedBySecond = nextLower is "s" or "ss";
                break;
            }

            if (precededByHour || followedBySecond)
            {
                tokens[i] = tokens[i] with { IsMinute = true };
            }
        }
    }

    private static List<string> SplitSections(string formatCode)
    {
        List<string> sections = [];
        StringBuilder current = new(formatCode.Length);
        bool inQuotes = false;

        for (int i = 0; i < formatCode.Length; i++)
        {
            char ch = formatCode[i];
            if (inQuotes)
            {
                current.Append(ch);
                if (ch == '"')
                {
                    inQuotes = false;
                }

                continue;
            }

            if (ch == '"')
            {
                inQuotes = true;
                current.Append(ch);
                continue;
            }

            if (ch == '\\' && i + 1 < formatCode.Length)
            {
                current.Append(ch);
                current.Append(formatCode[i + 1]);
                i++;
                continue;
            }

            if (ch == ';')
            {
                sections.Add(current.ToString());
                current.Clear();
                continue;
            }

            current.Append(ch);
        }

        sections.Add(current.ToString());
        return sections;
    }

    private static bool TrySelectConditionalSection(
        List<string> sections,
        double value,
        out string? selected,
        out bool negateForDisplay)
    {
        selected = null;
        negateForDisplay = false;
        bool hasAnyCondition = false;

        foreach (string section in sections)
        {
            if (TryEvaluateSectionCondition(section, value, out bool matched))
            {
                hasAnyCondition = true;
                if (matched)
                {
                    selected = section;
                    negateForDisplay = value < 0.0 && HasExplicitNegativeSignOrParens(section);
                    return true;
                }
            }
        }

        if (!hasAnyCondition)
        {
            return false;
        }

        // Fall back to the first unconditional section when no explicit condition matched.
        foreach (string section in sections)
        {
            if (!TryEvaluateSectionCondition(section, value, out _))
            {
                selected = section;
                negateForDisplay = false;
                return true;
            }
        }

        return false;
    }

    private static bool TryEvaluateSectionCondition(string section, double value, out bool matched)
    {
        matched = false;
        bool inQuotes = false;

        for (int i = 0; i < section.Length; i++)
        {
            char ch = section[i];
            if (inQuotes)
            {
                if (ch == '"')
                {
                    inQuotes = false;
                }

                continue;
            }

            if (ch == '"')
            {
                inQuotes = true;
                continue;
            }

            if (ch == '\\')
            {
                i++;
                continue;
            }

            if (ch != '[')
            {
                continue;
            }

            int close = section.IndexOf(']', i + 1);
            if (close < 0)
            {
                return false;
            }

            string token = section[(i + 1)..close].Trim();
            i = close;

            string? op = null;
            string? numPart = null;
            if (token.StartsWith(">=", StringComparison.Ordinal) ||
                token.StartsWith("<=", StringComparison.Ordinal) ||
                token.StartsWith("<>", StringComparison.Ordinal))
            {
                op = token[..2];
                numPart = token[2..].Trim();
            }
            else if (token.Length > 1 && token[0] is '>' or '<' or '=')
            {
                op = token[..1];
                numPart = token[1..].Trim();
            }

            if (op is not null &&
                double.TryParse(numPart, NumberStyles.Float, CultureInfo.InvariantCulture, out double threshold))
            {
                matched = op switch
                {
                    ">" => value > threshold,
                    ">=" => value >= threshold,
                    "<" => value < threshold,
                    "<=" => value <= threshold,
                    "=" => Math.Abs(value - threshold) < 1e-12,
                    "<>" => Math.Abs(value - threshold) >= 1e-12,
                    _ => false
                };
                return true;
            }
        }

        return false;
    }

    private static PdfColor? ExtractColorToken(string section)
    {
        int idx = 0;
        bool inQuotes = false;

        while (idx < section.Length)
        {
            char ch = section[idx];
            if (inQuotes)
            {
                if (ch == '"')
                {
                    inQuotes = false;
                }

                idx++;
                continue;
            }

            if (ch == '"')
            {
                inQuotes = true;
                idx++;
                continue;
            }

            if (ch == '[')
            {
                int close = section.IndexOf(']', idx + 1);
                if (close > idx)
                {
                    string token = section[(idx + 1)..close].Trim();
                    PdfColor? parsed = TryParseNamedColorToken(token);
                    if (parsed is not null)
                    {
                        return parsed;
                    }

                    idx = close + 1;
                    continue;
                }
            }

            idx++;
        }

        return null;
    }

    private static PdfColor? TryParseNamedColorToken(string token)
    {
        if (token.StartsWith("Color", StringComparison.OrdinalIgnoreCase) &&
            int.TryParse(token[5..].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out int colorIndex) &&
            colorIndex is >= 1 and <= 56)
        {
            // Excel [Color1..Color56] maps to indexed palette entries 8..63 (offset +7).
            return ExcelThemeColors.GetIndexedColor(colorIndex + 7);
        }

        return token.ToLowerInvariant() switch
        {
            "black" => PdfColor.Black,
            "white" => PdfColor.White,
            "red" => PdfColor.Red,
            "green" => PdfColor.Green,
            "blue" => PdfColor.Blue,
            "yellow" => new PdfColor(0xFF, 0xFF, 0x00),
            "magenta" => new PdfColor(0xFF, 0x00, 0xFF),
            "cyan" => new PdfColor(0x00, 0xFF, 0xFF),
            _ => null
        };
    }

    private static string StripConditionAndColorTokens(string section)
    {
        StringBuilder sb = new(section.Length);
        bool inQuotes = false;

        for (int i = 0; i < section.Length; i++)
        {
            char ch = section[i];
            if (inQuotes)
            {
                sb.Append(ch);
                if (ch == '"')
                {
                    inQuotes = false;
                }

                continue;
            }

            if (ch == '"')
            {
                inQuotes = true;
                sb.Append(ch);
                continue;
            }

            if (ch == '[')
            {
                int close = section.IndexOf(']', i + 1);
                if (close > i)
                {
                    string inner = section[(i + 1)..close].Trim();
                    string innerLower = inner.ToLowerInvariant();
                    bool keepBracket =
                        inner.StartsWith('$') ||
                        innerLower is "h" or "hh" or "m" or "mm" or "s" or "ss";

                    if (keepBracket)
                    {
                        sb.Append(section, i, close - i + 1);
                    }

                    i = close;
                    continue;
                }
            }

            sb.Append(ch);
        }

        return sb.ToString();
    }

    private static string ExtractBracketCurrencySymbol(string bracketContent)
    {
        // Format: "$<symbol>-<LCID>", e.g. "$₫-42A", "$-409", "$NT$-404"
        if (!bracketContent.StartsWith('$'))
        {
            return string.Empty;
        }

        int dash = bracketContent.IndexOf('-', 1);
        return dash > 1
            ? bracketContent[1..dash]
            : dash == 1
                ? string.Empty
                : bracketContent[1..];
    }

    private static string RenderLiteralOnlySection(string section)
    {
        StringBuilder sb = new(section.Length);
        bool inQuotes = false;

        for (int i = 0; i < section.Length; i++)
        {
            char ch = section[i];
            if (inQuotes)
            {
                if (ch == '"')
                {
                    inQuotes = false;
                }
                else
                {
                    sb.Append(ch);
                }

                continue;
            }

            if (ch == '"')
            {
                inQuotes = true;
                continue;
            }

            if (ch == '\\')
            {
                if (i + 1 < section.Length)
                {
                    sb.Append(section[i + 1]);
                    i++;
                }

                continue;
            }

            if (ch is '_' or '*')
            {
                if (i + 1 < section.Length)
                {
                    i++;
                }

                if (ch == '*' && sb.Length > 0 && sb[^1] != ' ')
                {
                    sb.Append(' ');
                }

                continue;
            }

            if (ch == '[')
            {
                int close = section.IndexOf(']', i + 1);
                if (close > i)
                {
                    string bracket = section[(i + 1)..close];
                    if (bracket.StartsWith('$'))
                    {
                        sb.Append(ExtractBracketCurrencySymbol(bracket));
                    }

                    i = close;
                    continue;
                }
            }

            sb.Append(ch);
        }

        return sb.ToString().Trim();
    }

    private static string RenderTextSection(string section, string text)
    {
        StringBuilder sb = new(section.Length + text.Length);
        bool inQuotes = false;

        for (int i = 0; i < section.Length; i++)
        {
            char ch = section[i];
            if (inQuotes)
            {
                if (ch == '"')
                {
                    inQuotes = false;
                }
                else
                {
                    sb.Append(ch);
                }

                continue;
            }

            if (ch == '"')
            {
                inQuotes = true;
                continue;
            }

            if (ch == '\\' && i + 1 < section.Length)
            {
                sb.Append(section[i + 1]);
                i++;
                continue;
            }

            if (ch is '_' or '*')
            {
                if (i + 1 < section.Length)
                {
                    i++;
                }

                sb.Append(' ');
                continue;
            }

            if (ch == '@')
            {
                sb.Append(text);
                continue;
            }

            sb.Append(ch);
        }

        return sb.ToString();
    }

    private static bool HasExplicitNegativeSignOrParens(string section)
    {
        bool inQuotes = false;
        bool inBrackets = false;

        for (int i = 0; i < section.Length; i++)
        {
            char ch = section[i];
            if (inQuotes)
            {
                if (ch == '"')
                {
                    inQuotes = false;
                }

                continue;
            }

            if (inBrackets)
            {
                if (ch == ']')
                {
                    inBrackets = false;
                }

                continue;
            }

            if (ch == '"')
            {
                inQuotes = true;
                continue;
            }

            if (ch == '[')
            {
                inBrackets = true;
                continue;
            }

            if (ch == '\\' || ch == '_' || ch == '*')
            {
                i++;
                continue;
            }

            if (ch == '(')
            {
                return true;
            }

            if (ch == '-')
            {
                bool isScientificSign = i > 0 && section[i - 1] is 'E' or 'e';
                if (!isScientificSign)
                {
                    return true;
                }
            }
        }

        return false;
    }

    private static bool ContainsNumericPlaceholder(string section)
    {
        bool inQuotes = false;
        bool inBrackets = false;
        for (int i = 0; i < section.Length; i++)
        {
            char ch = section[i];
            if (inQuotes)
            {
                if (ch == '"')
                {
                    inQuotes = false;
                }

                continue;
            }

            if (inBrackets)
            {
                if (ch == ']')
                {
                    inBrackets = false;
                }

                continue;
            }

            if (ch == '"')
            {
                inQuotes = true;
            }
            else if (ch == '[')
            {
                inBrackets = true;
            }
            else if (ch is '\\' or '_' or '*')
            {
                i++;
            }
            else if (ch is '0' or '#' or '?')
            {
                return true;
            }
        }

        return false;
    }

    private static bool ContainsUnquotedAt(string section)
    {
        bool inQuotes = false;
        for (int i = 0; i < section.Length; i++)
        {
            char ch = section[i];
            if (ch == '"')
            {
                inQuotes = !inQuotes;
            }
            else if (ch == '\\')
            {
                i++;
            }
            else if (!inQuotes && ch == '@')
            {
                return true;
            }
        }

        return false;
    }

    private static void AppendEscapedLiteral(StringBuilder sb, char ch)
    {
        if (ch is '#' or '0' or '.' or ',' or '%' or '‰' or 'E' or 'e' or ';' or '\\' or '\'' or '"')
        {
            sb.Append('\\');
        }

        sb.Append(ch);
    }

    private static void AppendQuotedLiteral(StringBuilder sb, string literal)
    {
        foreach (char ch in literal)
        {
            AppendEscapedLiteral(sb, ch);
        }
    }

    private static bool StartsWithIgnoreCase(string source, int index, string value) =>
        index + value.Length <= source.Length &&
        string.Equals(source.Substring(index, value.Length), value, StringComparison.OrdinalIgnoreCase);

    private static int To12Hour(int hour24)
    {
        int mod = hour24 % 12;
        return mod == 0 ? 12 : mod;
    }

    private static bool IsValidOaDate(double serial) =>
        serial is > -657435.0 and < 2958466.0;

    private readonly record struct DateToken(string Text, bool IsLiteral, bool IsMinute = false);
}
