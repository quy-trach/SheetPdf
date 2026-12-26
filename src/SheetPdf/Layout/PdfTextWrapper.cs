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
        return Wrap(text, maxWidth, s => font.MeasureTextWidth(s, fontSize));
    }

    /// <summary>
    /// Wraps <paramref name="text"/> to fit within <paramref name="maxWidth"/> PDF points using a fallback <paramref name="fontChain"/>.
    /// </summary>
    public static IReadOnlyList<string> Wrap(string text, double maxWidth, double fontSize, IReadOnlyList<PdfFont> fontChain)
    {
        ArgumentNullException.ThrowIfNull(fontChain);
        return Wrap(text, maxWidth, s => FontRegistry.MeasureTextWidth(s, fontSize, fontChain));
    }

    /// <summary>
    /// Wraps <paramref name="text"/> to fit within <paramref name="maxWidth"/> PDF points using a Standard 14 Type 1 font.
    /// </summary>
    public static IReadOnlyList<string> Wrap(string text, double maxWidth, double fontSize, PdfStandardFont font)
        => Wrap(text, maxWidth, s => PdfPageCanvas.MeasureTextWidth(s, fontSize, font));

    /// <summary>
    /// Wraps <paramref name="text"/> to fit within <paramref name="maxWidth"/> PDF points using the supplied width measurement callback.
    /// Always returns at least one line (empty string for empty input) and guarantees forward progress even on narrow widths.
    /// </summary>
    public static IReadOnlyList<string> Wrap(string text, double maxWidth, Func<string, double> measureWidth)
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

        // Normalize CRLF and standalone CR into LF so explicit hard line breaks are preserved cleanly.
        string normalizedNewlines = nfc.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
        string[] paragraphs = normalizedNewlines.Split('\n');

        var result = new List<string>(paragraphs.Length);
        const double epsilon = 0.01;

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

            foreach (string token in tokens)
            {
                bool isSpace = token.Length == 1 && token[0] == ' ';

                // Never begin a wrapped continuation line with a leading space.
                if (isSpace && currentLine.Length == 0)
                {
                    continue;
                }

                string candidate = currentLine.Length == 0 ? token : currentLine.ToString() + token;
                if (measureWidth(candidate) <= maxWidth + epsilon)
                {
                    currentLine.Append(token);
                    continue;
                }

                // Candidate exceeded maxWidth. Flush existing line if non-empty.
                if (currentLine.Length > 0)
                {
                    result.Add(currentLine.ToString().TrimEnd(' '));
                    currentLine.Clear();

                    if (isSpace)
                    {
                        continue;
                    }

                    // Retry token on the fresh line.
                    if (measureWidth(token) <= maxWidth + epsilon)
                    {
                        currentLine.Append(token);
                        continue;
                    }
                }

                // Token itself is wider than maxWidth: break cleanly by Unicode Rune (never splitting surrogate pairs).
                AppendHardBrokenToken(token, maxWidth, epsilon, measureWidth, currentLine, result);
            }

            if (currentLine.Length > 0)
            {
                result.Add(currentLine.ToString().TrimEnd(' '));
            }
        }

        return result.Count > 0 ? result : [string.Empty];
    }

    private static void AppendHardBrokenToken(
        string token,
        double maxWidth,
        double epsilon,
        Func<string, double> measureWidth,
        StringBuilder currentLine,
        List<string> lines)
    {
        foreach (Rune rune in token.EnumerateRunes())
        {
            string runeText = rune.ToString();
            string candidate = currentLine.Length == 0 ? runeText : currentLine.ToString() + runeText;

            if (currentLine.Length == 0 || measureWidth(candidate) <= maxWidth + epsilon)
            {
                currentLine.Append(runeText);
            }
            else
            {
                lines.Add(currentLine.ToString().TrimEnd(' '));
                currentLine.Clear();
                currentLine.Append(runeText);
            }
        }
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
