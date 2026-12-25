using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Template;

/// <summary>
/// Replaces placeholders or substrings across fragmented OpenXML <c>&lt;r&gt;</c> rich-text runs
/// while preserving each run's exact <c>&lt;rPr&gt;</c> character formatting.
/// </summary>
internal static class RichTextReplacer
{
    public static SharedStringItem ReplacePlaceholders(
        SharedStringItem source,
        IReadOnlyList<(PlaceholderToken Token, string Replacement)> replacements)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(replacements);

        if (replacements.Count == 0)
        {
            return source;
        }

        if (!source.IsRichText)
        {
            string replacedPlain = ApplyPlainReplacements(source.LogicalText, replacements);
            return SharedStringItem.FromPlainText(replacedPlain);
        }

        IReadOnlyList<RichTextRun> runs = source.Runs;
        if (runs.Count == 0)
        {
            return source;
        }

        // Build cumulative [start, end) character intervals for each original run
        (int Start, int End, RichTextRun Run)[] intervals = BuildIntervals(runs, out int totalLength);
        List<RichTextRun> projected = new(runs.Count + replacements.Count);

        int cursor = 0;
        foreach ((PlaceholderToken token, string replacement) in replacements)
        {
            if (token.StartIndex > cursor)
            {
                AppendOriginalSlice(intervals, cursor, token.StartIndex, projected);
            }

            if (!string.IsNullOrEmpty(replacement))
            {
                int stylePos = Math.Clamp(token.IdentifierIndex, 0, Math.Max(totalLength - 1, 0));
                XElement? ownerStyle = FindRunPropertiesAt(intervals, stylePos);
                AppendOrMergeRun(projected, replacement, ownerStyle);
            }

            cursor = token.EndIndex;
        }

        if (cursor < totalLength)
        {
            AppendOriginalSlice(intervals, cursor, totalLength, projected);
        }

        if (projected.Count == 0)
        {
            return SharedStringItem.FromPlainText(string.Empty);
        }

        return SharedStringItem.FromRuns(projected);
    }

    public static SharedStringItem ReplaceLiteralText(
        SharedStringItem source,
        string oldValue,
        string newValue)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentException.ThrowIfNullOrEmpty(oldValue);

        string logical = source.LogicalText;
        if (!logical.Contains(oldValue, StringComparison.Ordinal))
        {
            return source;
        }

        if (!source.IsRichText)
        {
            return SharedStringItem.FromPlainText(logical.Replace(oldValue, newValue, StringComparison.Ordinal));
        }

        List<(PlaceholderToken Token, string Replacement)> syntheticMatches = [];
        int searchPos = 0;
        while (searchPos <= logical.Length - oldValue.Length)
        {
            int idx = logical.IndexOf(oldValue, searchPos, StringComparison.Ordinal);
            if (idx < 0)
            {
                break;
            }

            PlaceholderToken matchToken = new(idx, oldValue.Length, idx, oldValue, string.Empty, null, null);
            syntheticMatches.Add((matchToken, newValue));
            searchPos = idx + oldValue.Length;
        }

        return ReplacePlaceholders(source, syntheticMatches);
    }

    private static string ApplyPlainReplacements(
        string text,
        IReadOnlyList<(PlaceholderToken Token, string Replacement)> replacements)
    {
        int estimatedLen = text.Length;
        foreach ((PlaceholderToken token, string rep) in replacements)
        {
            estimatedLen += rep.Length - token.Length;
        }

        System.Text.StringBuilder sb = new(Math.Max(estimatedLen, 0));
        int cursor = 0;
        foreach ((PlaceholderToken token, string rep) in replacements)
        {
            if (token.StartIndex > cursor)
            {
                sb.Append(text, cursor, token.StartIndex - cursor);
            }

            sb.Append(rep);
            cursor = token.EndIndex;
        }

        if (cursor < text.Length)
        {
            sb.Append(text, cursor, text.Length - cursor);
        }

        return sb.ToString();
    }

    private static (int Start, int End, RichTextRun Run)[] BuildIntervals(
        IReadOnlyList<RichTextRun> runs,
        out int totalLength)
    {
        (int Start, int End, RichTextRun Run)[] intervals = new (int, int, RichTextRun)[runs.Count];
        int offset = 0;
        for (int i = 0; i < runs.Count; i++)
        {
            RichTextRun r = runs[i];
            int start = offset;
            offset += r.Text.Length;
            intervals[i] = (start, offset, r);
        }

        totalLength = offset;
        return intervals;
    }

    private static void AppendOriginalSlice(
        (int Start, int End, RichTextRun Run)[] intervals,
        int sliceStart,
        int sliceEnd,
        List<RichTextRun> output)
    {
        if (sliceEnd <= sliceStart)
        {
            return;
        }

        foreach ((int start, int end, RichTextRun run) in intervals)
        {
            if (end <= sliceStart)
            {
                continue;
            }

            if (start >= sliceEnd)
            {
                break;
            }

            int overlapStart = Math.Max(start, sliceStart);
            int overlapEnd = Math.Min(end, sliceEnd);
            if (overlapEnd > overlapStart)
            {
                string fragment = run.Text.Substring(overlapStart - start, overlapEnd - overlapStart);
                AppendOrMergeRun(output, fragment, run.RunProperties);
            }
        }
    }

    private static XElement? FindRunPropertiesAt(
        (int Start, int End, RichTextRun Run)[] intervals,
        int charPos)
    {
        foreach ((int start, int end, RichTextRun run) in intervals)
        {
            if (charPos >= start && charPos < end)
            {
                return run.RunProperties;
            }
        }

        return intervals.Length > 0 ? intervals[^1].Run.RunProperties : null;
    }

    private static void AppendOrMergeRun(List<RichTextRun> runs, string text, XElement? rPr)
    {
        if (text.Length == 0)
        {
            return;
        }

        if (runs.Count > 0 && AreRunPropertiesEqual(runs[^1].RunProperties, rPr))
        {
            runs[^1].Text = string.Concat(runs[^1].Text, text);
            return;
        }

        runs.Add(new RichTextRun(text, rPr));
    }

    private static bool AreRunPropertiesEqual(XElement? left, XElement? right)
    {
        if (ReferenceEquals(left, right))
        {
            return true;
        }

        if (left is null || right is null)
        {
            return false;
        }

        return XNode.DeepEquals(left, right);
    }
}
