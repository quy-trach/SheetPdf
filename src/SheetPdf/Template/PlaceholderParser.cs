namespace SheetPdf.Template;

/// <summary>
/// Represents a parsed placeholder occurrence within a cell's logical text.
/// </summary>
internal readonly record struct PlaceholderToken(
    int StartIndex,
    int Length,
    int IdentifierIndex,
    string RawToken,
    string Path,
    string? FormatterName,
    string? FormatterArgument)
{
    public int EndIndex => StartIndex + Length;

    public bool HasFormatter => !string.IsNullOrEmpty(FormatterName);
}

/// <summary>
/// Parses <c>{{Path|Formatter:Arg}}</c> and optional Aspose Smart Marker (<c>&amp;=Root.Field</c>) tokens.
/// </summary>
internal static class PlaceholderParser
{
    public static List<PlaceholderToken> ParseTokens(string text, bool allowSmartMarkers)
    {
        List<PlaceholderToken> results = [];
        if (string.IsNullOrEmpty(text))
        {
            return results;
        }

        // 1. Check standalone Aspose Smart Marker cell (e.g., "&=result.Employee_Id" or "&=$CompanyName")
        if (allowSmartMarkers && TryParseSmartMarker(text, out PlaceholderToken smartToken))
        {
            results.Add(smartToken);
            return results;
        }

        // 2. Scan standard {{...}} placeholders left-to-right
        int pos = 0;
        while (pos < text.Length - 3)
        {
            int openIdx = text.IndexOf("{{", pos, StringComparison.Ordinal);
            if (openIdx < 0)
            {
                break;
            }

            int closeIdx = text.IndexOf("}}", openIdx + 2, StringComparison.Ordinal);
            if (closeIdx < 0)
            {
                break;
            }

            // If another "{{" appears before "}}", advance to the innermost "{{" (handles literal "{" before "{{Field}}")
            int nestedOpen = text.IndexOf("{{", openIdx + 2, StringComparison.Ordinal);
            if (nestedOpen >= 0 && nestedOpen < closeIdx)
            {
                pos = openIdx + 1;
                continue;
            }

            int bodyStart = openIdx + 2;
            int bodyLen = closeIdx - bodyStart;
            ReadOnlySpan<char> bodySpan = text.AsSpan(bodyStart, bodyLen);

            if (TryParseBody(bodySpan, bodyStart, out int identIdx, out string path, out string? fmtName, out string? fmtArg))
            {
                int totalLen = (closeIdx + 2) - openIdx;
                string rawToken = text.Substring(openIdx, totalLen);
                results.Add(new PlaceholderToken(openIdx, totalLen, identIdx, rawToken, path, fmtName, fmtArg));
                pos = closeIdx + 2;
            }
            else
            {
                pos = openIdx + 2;
            }
        }

        return results;
    }

    public static bool IsSinglePurePlaceholder(string text, IReadOnlyList<PlaceholderToken> tokens)
    {
        if (tokens.Count != 1)
        {
            return false;
        }

        PlaceholderToken single = tokens[0];
        if (single.HasFormatter)
        {
            return false;
        }

        return single.StartIndex == 0 && single.Length == text.Length;
    }

    private static bool TryParseSmartMarker(string text, out PlaceholderToken token)
    {
        token = default;
        ReadOnlySpan<char> trimmed = text.AsSpan().Trim();
        if (!trimmed.StartsWith("&=", StringComparison.Ordinal) || trimmed.Length <= 2)
        {
            return false;
        }

        int leadingTrimCount = 0;
        while (leadingTrimCount < text.Length && char.IsWhiteSpace(text[leadingTrimCount]))
        {
            leadingTrimCount++;
        }

        ReadOnlySpan<char> expr = trimmed[2..];
        int identOffsetInTrimmed = 2;

        // Aspose scalar markers sometimes write "&=$VarName"
        if (!expr.IsEmpty && expr[0] == '$')
        {
            expr = expr[1..];
            identOffsetInTrimmed++;
        }

        // Strip optional Aspose trailing parameter block such as "(numeric)" or "(horizontal)"
        int parenIdx = expr.IndexOf('(');
        if (parenIdx > 0 && expr[^1] == ')')
        {
            expr = expr[..parenIdx];
        }

        expr = expr.Trim();
        if (!IsValidPath(expr))
        {
            return false;
        }

        int identIndex = leadingTrimCount + identOffsetInTrimmed;
        string path = expr.ToString();

        // Span the full cell text [0..text.Length) so accidental outer spaces around "&=Field "
        // still qualify as a single pure placeholder for native Number/Date typing.
        token = new PlaceholderToken(
            0,
            text.Length,
            identIndex,
            text,
            path,
            null,
            null);
        return true;
    }

    private static bool TryParseBody(
        ReadOnlySpan<char> bodySpan,
        int bodyStartInText,
        out int identifierIndex,
        out string path,
        out string? formatterName,
        out string? formatterArg)
    {
        identifierIndex = bodyStartInText;
        path = string.Empty;
        formatterName = null;
        formatterArg = null;

        if (bodySpan.IsEmpty || bodySpan.IndexOfAny(['\r', '\n', '{', '}']) >= 0)
        {
            return false;
        }

        int pipeIdx = bodySpan.IndexOf('|');
        ReadOnlySpan<char> rawPathSpan = pipeIdx >= 0 ? bodySpan[..pipeIdx] : bodySpan;

        int leadingSpaces = 0;
        while (leadingSpaces < rawPathSpan.Length && char.IsWhiteSpace(rawPathSpan[leadingSpaces]))
        {
            leadingSpaces++;
        }

        ReadOnlySpan<char> trimmedPath = rawPathSpan.Trim();
        if (!IsValidPath(trimmedPath))
        {
            return false;
        }

        if (pipeIdx >= 0)
        {
            ReadOnlySpan<char> fmtSection = bodySpan[(pipeIdx + 1)..];
            int colonIdx = fmtSection.IndexOf(':');
            ReadOnlySpan<char> rawFmtName = colonIdx >= 0 ? fmtSection[..colonIdx] : fmtSection;
            ReadOnlySpan<char> trimmedFmtName = rawFmtName.Trim();

            if (trimmedFmtName.IsEmpty || !IsValidIdentifierSegment(trimmedFmtName, allowDollarStart: false))
            {
                return false;
            }

            formatterName = trimmedFmtName.ToString();
            if (colonIdx >= 0)
            {
                formatterArg = fmtSection[(colonIdx + 1)..].ToString();
            }
        }

        identifierIndex = bodyStartInText + leadingSpaces;
        path = trimmedPath.ToString();
        return true;
    }

    private static bool IsValidPath(ReadOnlySpan<char> pathSpan)
    {
        if (pathSpan.IsEmpty)
        {
            return false;
        }

        ReadOnlySpan<char> rem = pathSpan;
        while (!rem.IsEmpty)
        {
            int dot = rem.IndexOf('.');
            ReadOnlySpan<char> seg = dot >= 0 ? rem[..dot] : rem;
            if (!IsValidIdentifierSegment(seg, allowDollarStart: true))
            {
                return false;
            }

            if (dot < 0)
            {
                break;
            }

            rem = rem[(dot + 1)..];
            if (rem.IsEmpty)
            {
                return false;
            }
        }

        return true;
    }

    private static bool IsValidIdentifierSegment(ReadOnlySpan<char> segment, bool allowDollarStart)
    {
        if (segment.IsEmpty)
        {
            return false;
        }

        char first = segment[0];
        bool validStart = char.IsLetter(first) || first == '_' || (allowDollarStart && first == '$');
        if (!validStart)
        {
            return false;
        }

        for (int i = 1; i < segment.Length; i++)
        {
            char ch = segment[i];
            if (!char.IsLetterOrDigit(ch) && ch != '_')
            {
                return false;
            }
        }

        return true;
    }
}
