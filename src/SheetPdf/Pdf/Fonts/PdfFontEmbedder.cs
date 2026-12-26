using System.Globalization;
using System.Text;

namespace SheetPdf.Pdf.Fonts;

/// <summary>
/// Embeds a <see cref="PdfFont"/> into a <see cref="PdfWriter"/> as an ISO 32000-1 Type 0 composite font
/// (<c>/Subtype /Type0</c>, <c>/CIDFontType2</c>, <c>/Identity-H</c>, <c>/FontFile2</c>, and <c>/ToUnicode</c> CMap).
/// </summary>
internal static class PdfFontEmbedder
{
    private const int MaxCMapEntriesPerBlock = 100;

    /// <summary>
    /// Emits all five linked PDF objects for <paramref name="font"/> and returns the top-level
    /// <c>/Type0</c> font dictionary object ID to reference from page <c>/Resources</c>.
    /// </summary>
    public static int Embed(
        PdfWriter writer,
        PdfFont font,
        IReadOnlyDictionary<ushort, int> usedGlyphToUnicode,
        bool compressStreams,
        bool subsetFont = true)
    {
        TrueTypeFontData data = font.Data;
        byte[] ttfBytes;
        string fontName;

        if (subsetFont && TrueTypeSubsetter.CanSubset(data))
        {
            TrueTypeSubsetResult subset = TrueTypeSubsetter.Subset(data, usedGlyphToUnicode.Keys);
            ttfBytes = subset.TtfBytes;
            fontName = string.Create(CultureInfo.InvariantCulture, $"{subset.SubsetTag}+{data.PostScriptName}");
        }
        else
        {
            ttfBytes = data.GetStandaloneTtfBytes();
            fontName = data.PostScriptName;
        }

        // 1. /FontFile2 — Standalone or subsetted SFNT .ttf stream (with required /Length1 uncompressed byte length).
        string fontFileExtra = string.Create(CultureInfo.InvariantCulture, $"/Length1 {ttfBytes.Length}");
        int fontFileObjectId = writer.AddStreamObject(fontFileExtra, ttfBytes, compress: compressStreams);

        // 2. /FontDescriptor — Geometry, flags, and link to /FontFile2.
        int flags = ComputePdfFontFlags(data);
        int xMin = data.ToPdfUnits(data.XMin);
        int yMin = data.ToPdfUnits(data.YMin);
        int xMax = data.ToPdfUnits(data.XMax);
        int yMax = data.ToPdfUnits(data.YMax);
        int ascent = data.ToPdfUnits(data.Ascent);
        int descent = data.ToPdfUnits(data.Descent);
        int capHeight = data.ToPdfUnits(data.CapHeight);
        int stemV = data.IsBold ? 120 : 80;
        string italicAngle = PdfFormatting.FormatNumber(data.ItalicAngle);

        string descriptorDict = string.Create(
            CultureInfo.InvariantCulture,
            $"<< /Type /FontDescriptor /FontName /{fontName} /Flags {flags} /FontBBox [{xMin} {yMin} {xMax} {yMax}] /ItalicAngle {italicAngle} /Ascent {ascent} /Descent {descent} /CapHeight {capHeight} /StemV {stemV} /FontFile2 {fontFileObjectId} 0 R >>");
        int descriptorObjectId = writer.AddObject(descriptorDict);

        // 3. /ToUnicode CMap — Reverse mapping GID -> Unicode (UTF-16BE, chunked <= 100 entries/block).
        byte[] toUnicodeBytes = BuildToUnicodeCMap(usedGlyphToUnicode);
        int toUnicodeObjectId = writer.AddStreamObject(
            extraDictionaryEntries: null,
            payload: toUnicodeBytes,
            compress: compressStreams);

        // 4. /CIDFontType2 — Descendant font with compact /W width array and /CIDToGIDMap /Identity.
        int defaultWidth = data.AdvanceWidths.Length > 0 ? data.ToPdfUnits(data.AdvanceWidths[0]) : 1000;
        if (defaultWidth <= 0)
        {
            defaultWidth = 1000;
        }

        string widthsArray = BuildWidthsArray(data, usedGlyphToUnicode.Keys);
        string cidFontDict = string.Create(
            CultureInfo.InvariantCulture,
            $"<< /Type /Font /Subtype /CIDFontType2 /BaseFont /{fontName} /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /FontDescriptor {descriptorObjectId} 0 R /DW {defaultWidth} /W [{widthsArray}] /CIDToGIDMap /Identity >>");
        int cidFontObjectId = writer.AddObject(cidFontDict);

        // 5. /Type0 — Top-level composite font referenced by page /Resources.
        string type0Dict = string.Create(
            CultureInfo.InvariantCulture,
            $"<< /Type /Font /Subtype /Type0 /BaseFont /{fontName} /Encoding /Identity-H /DescendantFonts [{cidFontObjectId} 0 R] /ToUnicode {toUnicodeObjectId} 0 R >>");
        return writer.AddObject(type0Dict);
    }

    /// <summary>
    /// Builds an ISO 32000-1 §9.10.3 / Adobe Technical Note #5411 <c>/ToUnicode</c> CMap mapping 2-byte Glyph IDs
    /// back to UTF-16BE Unicode scalar values (supporting both BMP and Supplementary Plane surrogate pairs).
    /// </summary>
    internal static byte[] BuildToUnicodeCMap(IReadOnlyDictionary<ushort, int> usedGlyphToUnicode)
    {
        var entries = usedGlyphToUnicode
            .Where(static kv => kv.Key != 0 && kv.Value >= 0 && kv.Value <= 0x10FFFF)
            .OrderBy(static kv => kv.Key)
            .ToList();

        var sb = new StringBuilder(512 + (entries.Count * 16));
        sb.Append("/CIDInit /ProcSet findresource begin\n");
        sb.Append("12 dict begin\n");
        sb.Append("begincmap\n");
        sb.Append("/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n");
        sb.Append("/CMapName /Adobe-Identity-UCS def\n");
        sb.Append("/CMapType 2 def\n");
        sb.Append("1 begincodespacerange\n");
        sb.Append("<0000> <FFFF>\n");
        sb.Append("endcodespacerange\n");

        Span<char> utf16Buf = stackalloc char[2];
        for (int i = 0; i < entries.Count; i += MaxCMapEntriesPerBlock)
        {
            int count = Math.Min(MaxCMapEntriesPerBlock, entries.Count - i);
            sb.AppendFormat(CultureInfo.InvariantCulture, "{0} beginbfchar\n", count);

            for (int j = 0; j < count; j++)
            {
                KeyValuePair<ushort, int> pair = entries[i + j];
                var rune = new Rune(pair.Value);
                int utf16Len = rune.EncodeToUtf16(utf16Buf);

                sb.Append('<');
                sb.Append(pair.Key.ToString("X4", CultureInfo.InvariantCulture));
                sb.Append("> <");
                for (int k = 0; k < utf16Len; k++)
                {
                    sb.Append(((ushort)utf16Buf[k]).ToString("X4", CultureInfo.InvariantCulture));
                }

                sb.Append(">\n");
            }

            sb.Append("endbfchar\n");
        }

        sb.Append("endcmap\n");
        sb.Append("CMapName currentdict /CMap defineresource pop\n");
        sb.Append("end\n");
        sb.Append("end\n");

        return Encoding.ASCII.GetBytes(sb.ToString());
    }

    /// <summary>
    /// Formats a compact PDF <c>/W</c> array by grouping contiguous used Glyph IDs into <c>startGid [w0 w1 ...]</c> runs.
    /// </summary>
    internal static string BuildWidthsArray(TrueTypeFontData data, IEnumerable<ushort> usedGlyphIds)
    {
        var sortedGids = new SortedSet<ushort>(usedGlyphIds) { 0 };
        var sb = new StringBuilder(sortedGids.Count * 6);

        int runStart = -1;
        int prevGid = -1;
        var runWidths = new List<int>();

        foreach (ushort gid in sortedGids)
        {
            int width = gid < data.AdvanceWidths.Length
                ? data.ToPdfUnits(data.AdvanceWidths[gid])
                : 0;

            if (runStart < 0)
            {
                runStart = gid;
                prevGid = gid;
                runWidths.Add(width);
            }
            else if (gid == prevGid + 1)
            {
                prevGid = gid;
                runWidths.Add(width);
            }
            else
            {
                AppendWidthRun(sb, runStart, runWidths);
                runStart = gid;
                prevGid = gid;
                runWidths.Clear();
                runWidths.Add(width);
            }
        }

        if (runStart >= 0)
        {
            AppendWidthRun(sb, runStart, runWidths);
        }

        return sb.ToString();
    }

    private static void AppendWidthRun(StringBuilder sb, int startGid, List<int> widths)
    {
        if (sb.Length > 0)
        {
            sb.Append(' ');
        }

        sb.Append(startGid.ToString(CultureInfo.InvariantCulture));
        sb.Append(" [");
        for (int i = 0; i < widths.Count; i++)
        {
            if (i > 0)
            {
                sb.Append(' ');
            }

            sb.Append(widths[i].ToString(CultureInfo.InvariantCulture));
        }

        sb.Append(']');
    }

    private static int ComputePdfFontFlags(TrueTypeFontData data)
    {
        // ISO 32000-1 Table 123: Bit 6 (32) = Nonsymbolic; Bit 1 (1) = FixedPitch; Bit 7 (64) = Italic.
        int flags = 32;
        if (data.IsFixedPitch)
        {
            flags |= 1;
        }

        if (data.IsItalic)
        {
            flags |= 64;
        }

        return flags;
    }
}
