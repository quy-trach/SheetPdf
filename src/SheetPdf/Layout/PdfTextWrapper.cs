using System.Text;

namespace SheetPdf;

/// <summary>
/// Glyph-accurate multilingual text line wrapper supporting Unicode NFC normalization (Vietnamese),
/// word-boundary wrapping (Latin/European), natural character breaking for CJK scripts (Traditional/Simplified Chinese),
/// explicit newline preservation, and safe hard-breaking for overflowing long tokens.
/// </summary>
public static class PdfTextWrapper
{
    /// <summary>
    /// Wraps <paramref name="text"/> to fit within <paramref name="maxWidth"/> PDF points using a <see cref="PdfFont"/>.
    /// </summary>
    public static IReadOnlyList<string> Wrap(string text, double maxWidth, double fontSize, PdfFont font)
    {
        ArgumentNullException.ThrowIfNull(font);
        return WrapCore(text, maxWidth, s => font.MeasureTextWidth(s, fontSize), isAdditive: true);
    }

    /// <summary>
    /// Wraps <paramref name="text"/> to fit within <paramref name="maxWidth"/> PDF points using a fallback <paramref name="fontChain"/>.
    /// </summary>
    public static IReadOnlyList<string> Wrap(string text, double maxWidth, double fontSize, IReadOnlyList<PdfFont> fontChain)
    {
        ArgumentNullException.ThrowIfNull(fontChain);
        return WrapCore(text, maxWidth, s => FontRegistry.MeasureTextWidth(s, fontSize, fontChain), isAdditive: true);
    }

    /// <summary>
    /// Wraps <paramref name="text"/> to fit within <paramref name="maxWidth"/> PDF points using a Standard 14 Type 1 font.
    /// </summary>
    public static IReadOnlyList<string> Wrap(string text, double maxWidth, double fontSize, PdfStandardFont font)
        => WrapCore(text, maxWidth, s => PdfPageCanvas.MeasureTextWidth(s, fontSize, font), isAdditive: true);

    /// <summary>
    /// Wraps <paramref name="text"/> to fit within <paramref name="maxWidth"/> PDF points using the supplied width measurement callback.
    /// Always returns at least one line (empty string for empty input) and guarantees forward progress even on narrow widths.
    /// </summary>
    public static IReadOnlyList<string> Wrap(string text, double maxWidth, Func<string, double> measureWidth)
        => WrapCore(text, maxWidth, measureWidth, isAdditive: false);

    private static List<string> WrapCore(
        string text,
        double maxWidth,
        Func<string, double> measureWidth,
        bool isAdditive)
    {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(measureWidth);

        if (!double.IsFinite(maxWidth) || maxWidth <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(maxWidth), maxWidth, "Maximum line width must be finite and greater than zero.");
        }

        if (text.Length == 0)
        {
            return [string.Empty];
        }

        string nfc = text.IsNormalized(NormalizationForm.FormC)
            ? text
            : text.Normalize(NormalizationForm.FormC);

        // Fast path: single-line text without explicit line breaks that fits as-is avoids Split/List allocations.
        bool hasNewline = nfc.Contains('\n', StringComparison.Ordinal) || nfc.Contains('\r', StringComparison.Ordinal);
        const double epsilon = 0.01;
        if (!hasNewline && measureWidth(nfc) <= maxWidth + epsilon)
        {
            return [nfc];
        }

        // Normalize CRLF and standalone CR into LF so explicit hard line breaks are preserved cleanly.
        string normalizedNewlines = hasNewline
            ? nfc.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n')
            : nfc;
        string[] paragraphs = hasNewline ? normalizedNewlines.Split('\n') : [normalizedNewlines];

        var result = new List<string>(paragraphs.Length);

        foreach (string paragraph in paragraphs)
        {
            if (paragraph.Length == 0)
            {
                result.Add(string.Empty);
                continue;
            }

            if (measureWidth(paragraph) <= maxWidth + epsilon)
            {
                result.Add(paragraph);
                continue;
            }

            List<string> tokens = TokenizeParagraph(paragraph);
            var currentLine = new StringBuilder();
            double currentWidth = 0.0;

            foreach (string token in tokens)
            {
                bool isSpace = token.Length == 1 && token[0] == ' ';

                // Never begin a wrapped continuation line with a leading space.
                if (isSpace && currentLine.Length == 0)
                {
                    continue;
                }

                double tokenWidth = isAdditive ? measureWidth(token) : 0.0;
                bool fits = isAdditive
                    ? currentWidth + tokenWidth <= maxWidth + epsilon
                    : measureWidth(currentLine.Length == 0 ? token : currentLine.ToString() + token) <= maxWidth + epsilon;

                if (fits)
                {
                    currentLine.Append(token);
                    currentWidth += tokenWidth;
                    continue;
                }

                // Candidate exceeded maxWidth. Flush existing line if non-empty.
                if (currentLine.Length > 0)
                {
                    result.Add(currentLine.ToString().TrimEnd(' '));
                    currentLine.Clear();
                    currentWidth = 0.0;

                    if (isSpace)
                    {
                        continue;
                    }

                    // Retry token on the fresh line.
                    bool fitsFresh = isAdditive
                        ? tokenWidth <= maxWidth + epsilon
                        : measureWidth(token) <= maxWidth + epsilon;
                    if (fitsFresh)
                    {
                        currentLine.Append(token);
                        currentWidth = tokenWidth;
                        continue;
                    }
                }

                // Token itself is wider than maxWidth: break cleanly by Unicode Rune (never splitting surrogate pairs).
                currentWidth = AppendHardBrokenToken(token, maxWidth, epsilon, measureWidth, isAdditive, currentLine, currentWidth, result);
            }

            if (currentLine.Length > 0)
            {
                result.Add(currentLine.ToString().TrimEnd(' '));
            }
        }

        return result.Count > 0 ? result : [string.Empty];
    }

    private static double AppendHardBrokenToken(
        string token,
        double maxWidth,
        double epsilon,
        Func<string, double> measureWidth,
        bool isAdditive,
        StringBuilder currentLine,
        double currentWidth,
        List<string> lines)
    {
        foreach (Rune rune in token.EnumerateRunes())
        {
            string runeText = rune.ToString();
            double runeWidth = isAdditive ? measureWidth(runeText) : 0.0;
            bool fits = currentLine.Length == 0 ||
                (isAdditive
                    ? currentWidth + runeWidth <= maxWidth + epsilon
                    : measureWidth(currentLine.ToString() + runeText) <= maxWidth + epsilon);

            if (fits)
            {
                currentLine.Append(runeText);
                currentWidth += runeWidth;
            }
            else
            {
                lines.Add(currentLine.ToString().TrimEnd(' '));
                currentLine.Clear();
                currentLine.Append(runeText);
                currentWidth = runeWidth;
            }
        }

        return currentWidth;
    }

    /// <summary>
    /// Splits a paragraph into natural wrap tokens: spaces, CJK single-character units (with closing-punctuation
    /// attached to the preceding token), and Latin/Vietnamese words (allowing breaks after hyphens or slashes).
    /// </summary>
    private static List<string> TokenizeParagraph(string paragraph)
    {
        var tokens = new List<string>();
        var word = new StringBuilder();
        var pendingOpening = new StringBuilder();

        foreach (Rune rune in paragraph.EnumerateRunes())
        {
            int cp = rune.Value;

            if (cp == '\t' || cp == ' ')
            {
                if (pendingOpening.Length > 0)
                {
                    word.Append(pendingOpening);
                    pendingOpening.Clear();
                }

                FlushWord(word, tokens);
                tokens.Add(" ");
                continue;
            }

            if (cp < 0x20 || cp == 0x7F)
            {
                continue;
            }

            if (IsCjkOpeningPunctuation(cp))
            {
                FlushWord(word, tokens);
                pendingOpening.Append(rune);
                continue;
            }

            if (IsCjkClosingPunctuation(cp))
            {
                if (pendingOpening.Length > 0)
                {
                    word.Append(pendingOpening);
                    pendingOpening.Clear();
                }

                // Keep closing punctuation (e.g. ）, 。, ，) glued to the preceding token so it never starts a line.
                if (word.Length > 0)
                {
                    word.Append(rune);
                    FlushWord(word, tokens);
                }
                else if (tokens.Count > 0 && tokens[^1] != " ")
                {
                    tokens[^1] += rune.ToString();
                }
                else
                {
                    tokens.Add(rune.ToString());
                }

                continue;
            }

            if (IsCjkBreakable(cp))
            {
                FlushWord(word, tokens);
                if (pendingOpening.Length > 0)
                {
                    pendingOpening.Append(rune);
                    tokens.Add(pendingOpening.ToString());
                    pendingOpening.Clear();
                }
                else
                {
                    tokens.Add(rune.ToString());
                }

                continue;
            }

            if (pendingOpening.Length > 0)
            {
                word.Append(pendingOpening);
                pendingOpening.Clear();
            }

            word.Append(rune);

            // Allow natural line breaks immediately after '-' or '/' in long compound codes or paths.
            if (cp is '-' or '/')
            {
                FlushWord(word, tokens);
            }
        }

        if (pendingOpening.Length > 0)
        {
            word.Append(pendingOpening);
        }

        FlushWord(word, tokens);
        return tokens;
    }

    private static void FlushWord(StringBuilder word, List<string> tokens)
    {
        if (word.Length > 0)
        {
            tokens.Add(word.ToString());
            word.Clear();
        }
    }

    private static bool IsCjkBreakable(int cp)
        => (cp >= 0x2E80 && cp <= 0x2FFF)   // CJK Radicals / Kangxi
        || (cp >= 0x3040 && cp <= 0x30FF)   // Hiragana & Katakana
        || (cp >= 0x3400 && cp <= 0x4DBF)   // CJK Unified Ideographs Extension A
        || (cp >= 0x4E00 && cp <= 0x9FFF)   // CJK Unified Ideographs
        || (cp >= 0xAC00 && cp <= 0xD7AF)   // Hangul Syllables
        || (cp >= 0xF900 && cp <= 0xFAFF)   // CJK Compatibility Ideographs
        || (cp >= 0x20000 && cp <= 0x2FA1F); // CJK Extensions B..G

    private static bool IsCjkOpeningPunctuation(int cp)
        => cp is 0x3008 // 〈
            or 0x300A   // 《
            or 0x300C   // 「
            or 0x300E   // 『
            or 0x3010   // 【
            or 0xFF08;  // （

    private static bool IsCjkClosingPunctuation(int cp)
        => cp is 0x3001 // 、
            or 0x3002   // 。
            or 0x3009   // 〉
            or 0x300B   // 》
            or 0x300D   // 」
            or 0x300F   // 』
            or 0x3011   // 】
            or 0xFF01   // ！
            or 0xFF09   // ）
            or 0xFF0C   // ，
            or 0xFF1A   // ：
            or 0xFF1B   // ；
            or 0xFF1F;  // ？
}
