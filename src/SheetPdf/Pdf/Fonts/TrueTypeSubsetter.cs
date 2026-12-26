using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;

namespace SheetPdf.Pdf.Fonts;

/// <summary>
/// Result of subsetting a TrueType font for PDF <c>/FontFile2</c> embedding.
/// </summary>
internal readonly record struct TrueTypeSubsetResult(
    byte[] TtfBytes,
    string SubsetTag,
    int KeptGlyphCount);

/// <summary>
/// Pure C# GID-preserving TrueType (<c>glyf</c>/<c>loca</c>) font subsetter with recursive composite glyph
/// resolution (mandatory for Vietnamese diacritics and Adobe Acrobat validation).
/// </summary>
internal static class TrueTypeSubsetter
{
    // OpenType glyf composite component flags (ISO/IEC 14496-22 §5.3.2)
    private const ushort Arg1And2AreWords = 0x0001;
    private const ushort WeHaveAScale = 0x0008;
    private const ushort MoreComponents = 0x0020;
    private const ushort WeHaveAnXAndYScale = 0x0040;
    private const ushort WeHaveATwoByTwo = 0x0080;

    // Maximum byte offset representable in short (uint16 * 2) loca format.
    private const int MaxShortLocaGlyfBytes = 0xFFFF * 2;

    /// <summary>
    /// Returns <see langword="true"/> if the font contains the <c>glyf</c> and <c>loca</c> tables required for subsetting.
    /// </summary>
    public static bool CanSubset(TrueTypeFontData data)
        => data.Tables.ContainsKey("glyf") && data.Tables.ContainsKey("loca");

    /// <summary>
    /// Produces a minimal, checksum-valid standalone SFNT <c>.ttf</c> containing only the outlines of
    /// <paramref name="usedGlyphIds"/> (plus GID 0 and all recursively referenced composite glyph components).
    /// Original GID numbering is preserved so PDF <c>/CIDToGIDMap /Identity</c>, <c>/W</c>, <c>/ToUnicode</c>,
    /// and composite component indices remain 100% invariant.
    /// </summary>
    public static TrueTypeSubsetResult Subset(TrueTypeFontData data, IEnumerable<ushort> usedGlyphIds)
    {
        ArgumentNullException.ThrowIfNull(data);
        ArgumentNullException.ThrowIfNull(usedGlyphIds);

        TrueTypeTableRecord headRec = data.Tables["head"];
        TrueTypeTableRecord hheaRec = data.Tables["hhea"];
        TrueTypeTableRecord maxpRec = data.Tables["maxp"];
        TrueTypeTableRecord hmtxRec = data.Tables["hmtx"];
        TrueTypeTableRecord locaRec = data.Tables["loca"];
        TrueTypeTableRecord glyfRec = data.Tables["glyf"];

        ReadOnlySpan<byte> src = data.SourceBytes;
        int numGlyphs = data.NumGlyphs;

        // 1. Parse original loca offsets (numGlyphs + 1 entries).
        int[] oldLoca = ReadLocaOffsets(src.Slice(locaRec.Offset, locaRec.Length), numGlyphs, data.IndexToLocFormat, glyfRec.Length);

        // 2. Recursively expand used glyph IDs to include every component of composite glyphs (BFS).
        HashSet<ushort> keptGlyphs = ResolveCompositeClosure(
            src.Slice(glyfRec.Offset, glyfRec.Length),
            oldLoca,
            numGlyphs,
            usedGlyphIds);

        // 3. Build compact glyf table (4-byte aligned per kept glyph) and matching new loca offsets.
        int[] newLocaOffsets = new int[numGlyphs + 1];
        int totalGlyfBytes = 0;

        for (int gid = 0; gid < numGlyphs; gid++)
        {
            newLocaOffsets[gid] = totalGlyfBytes;
            if (keptGlyphs.Contains((ushort)gid))
            {
                int len = oldLoca[gid + 1] - oldLoca[gid];
                if (len > 0)
                {
                    totalGlyfBytes += Align4(len);
                }
            }
        }

        newLocaOffsets[numGlyphs] = totalGlyfBytes;

        byte[] newGlyf = new byte[Math.Max(4, totalGlyfBytes)];
        ReadOnlySpan<byte> oldGlyfSpan = src.Slice(glyfRec.Offset, glyfRec.Length);

        for (int gid = 0; gid < numGlyphs; gid++)
        {
            if (!keptGlyphs.Contains((ushort)gid))
            {
                continue;
            }

            int oldStart = oldLoca[gid];
            int len = oldLoca[gid + 1] - oldStart;
            if (len > 0)
            {
                oldGlyfSpan.Slice(oldStart, len).CopyTo(newGlyf.AsSpan(newLocaOffsets[gid], len));
            }
        }

        // 4. Encode loca using short format (uint16 / 2) whenever glyf fits within 131,070 bytes.
        bool useShortLoca = totalGlyfBytes <= MaxShortLocaGlyfBytes;
        byte[] newLoca = BuildLocaTable(newLocaOffsets, useShortLoca);

        // 5. Clone head table and update indexToLocFormat (byte offset 50).
        byte[] newHead = src.Slice(headRec.Offset, headRec.Length).ToArray();
        BinaryPrimitives.WriteInt16BigEndian(newHead.AsSpan(50, 2), useShortLoca ? (short)0 : (short)1);

        // 6. Build sparse hmtx table (zero unused entries so ZLibStream compresses them to <1 KB,
        //    while always preserving the last longHorMetric entry inherited by tail glyphs).
        byte[] newHmtx = BuildSparseHmtx(src.Slice(hmtxRec.Offset, hmtxRec.Length), src.Slice(hheaRec.Offset, hheaRec.Length), numGlyphs, keptGlyphs);

        // 7. Assemble minimal required TrueType tables + optional hinting tables (cvt, fpgm, prep) + minimal post v3.0.
        var tables = new List<(string Tag, ReadOnlyMemory<byte> Data)>(10)
        {
            ("head", newHead),
            ("hhea", new ReadOnlyMemory<byte>(data.SourceBytes, hheaRec.Offset, hheaRec.Length)),
            ("maxp", new ReadOnlyMemory<byte>(data.SourceBytes, maxpRec.Offset, maxpRec.Length)),
            ("hmtx", newHmtx),
            ("loca", newLoca),
            ("glyf", newGlyf),
            ("post", BuildMinimalPostV3(data))
        };

        // Preserve TrueType hinting tables when present so glyph bytecode renders crisply in Adobe Acrobat / Foxit.
        foreach (string hintTag in new[] { "cvt ", "fpgm", "prep" })
        {
            if (data.Tables.TryGetValue(hintTag, out TrueTypeTableRecord hintRec) && hintRec.Length > 0)
            {
                tables.Add((hintTag, new ReadOnlyMemory<byte>(data.SourceBytes, hintRec.Offset, hintRec.Length)));
            }
        }

        byte[] subsetTtf = TrueTypeTableDirectory.AssembleTtf(tables);
        string subsetTag = ComputeDeterministicSubsetTag(data.PostScriptName, keptGlyphs);

        return new TrueTypeSubsetResult(subsetTtf, subsetTag, keptGlyphs.Count);
    }

    internal static HashSet<ushort> ResolveCompositeClosure(
        ReadOnlySpan<byte> glyfSpan,
        int[] locaOffsets,
        int numGlyphs,
        IEnumerable<ushort> initialGlyphs)
    {
        var kept = new HashSet<ushort> { 0 };
        var queue = new Queue<ushort>();
        queue.Enqueue(0);

        foreach (ushort gid in initialGlyphs)
        {
            if (gid < numGlyphs && kept.Add(gid))
            {
                queue.Enqueue(gid);
            }
        }

        while (queue.Count > 0)
        {
            ushort gid = queue.Dequeue();
            int start = locaOffsets[gid];
            int end = locaOffsets[gid + 1];
            int len = end - start;

            // A composite glyph requires at least the 10-byte header + 4 bytes for the first component.
            if (len < 14 || start < 0 || end > glyfSpan.Length)
            {
                continue;
            }

            ReadOnlySpan<byte> glyph = glyfSpan.Slice(start, len);
            short numberOfContours = BinaryPrimitives.ReadInt16BigEndian(glyph.Slice(0, 2));
            if (numberOfContours >= 0)
            {
                continue; // Simple glyph
            }

            int pos = 10;
            while (pos + 4 <= glyph.Length)
            {
                ushort flags = BinaryPrimitives.ReadUInt16BigEndian(glyph.Slice(pos, 2));
                ushort componentGid = BinaryPrimitives.ReadUInt16BigEndian(glyph.Slice(pos + 2, 2));
                pos += 4;

                if (componentGid < numGlyphs && kept.Add(componentGid))
                {
                    queue.Enqueue(componentGid);
                }

                // Advance past arguments (x/y offsets or point indices).
                pos += (flags & Arg1And2AreWords) != 0 ? 4 : 2;

                // Advance past optional affine transform parameters.
                if ((flags & WeHaveAScale) != 0)
                {
                    pos += 2;
                }
                else if ((flags & WeHaveAnXAndYScale) != 0)
                {
                    pos += 4;
                }
                else if ((flags & WeHaveATwoByTwo) != 0)
                {
                    pos += 8;
                }

                if ((flags & MoreComponents) == 0)
                {
                    break;
                }
            }
        }

        return kept;
    }

    private static int[] ReadLocaOffsets(ReadOnlySpan<byte> locaSpan, int numGlyphs, short indexToLocFormat, int glyfLength)
    {
        int entryCount = numGlyphs + 1;
        int[] offsets = new int[entryCount];

        if (indexToLocFormat == 0)
        {
            if (locaSpan.Length < entryCount * 2)
            {
                throw new InvalidDataException($"TrueType short 'loca' table is too short ({locaSpan.Length} bytes for {entryCount} entries).");
            }

            for (int i = 0; i < entryCount; i++)
            {
                int off = BinaryPrimitives.ReadUInt16BigEndian(locaSpan.Slice(i * 2, 2)) * 2;
                offsets[i] = Math.Clamp(off, 0, glyfLength);
            }
        }
        else if (indexToLocFormat == 1)
        {
            if (locaSpan.Length < entryCount * 4)
            {
                throw new InvalidDataException($"TrueType long 'loca' table is too short ({locaSpan.Length} bytes for {entryCount} entries).");
            }

            for (int i = 0; i < entryCount; i++)
            {
                uint offU32 = BinaryPrimitives.ReadUInt32BigEndian(locaSpan.Slice(i * 4, 4));
                offsets[i] = offU32 > (uint)glyfLength ? glyfLength : (int)offU32;
            }
        }
        else
        {
            throw new InvalidDataException($"Unsupported TrueType head.indexToLocFormat value {indexToLocFormat}.");
        }

        // Guard against any non-monotonic corrupt offset in third-party fonts.
        for (int i = 0; i < numGlyphs; i++)
        {
            if (offsets[i + 1] < offsets[i])
            {
                offsets[i + 1] = offsets[i];
            }
        }

        return offsets;
    }

    private static byte[] BuildLocaTable(int[] offsets, bool useShortFormat)
    {
        if (useShortFormat)
        {
            byte[] loca = new byte[offsets.Length * 2];
            for (int i = 0; i < offsets.Length; i++)
            {
                BinaryPrimitives.WriteUInt16BigEndian(loca.AsSpan(i * 2, 2), (ushort)(offsets[i] >> 1));
            }

            return loca;
        }
        else
        {
            byte[] loca = new byte[offsets.Length * 4];
            for (int i = 0; i < offsets.Length; i++)
            {
                BinaryPrimitives.WriteUInt32BigEndian(loca.AsSpan(i * 4, 4), (uint)offsets[i]);
            }

            return loca;
        }
    }

    private static byte[] BuildSparseHmtx(
        ReadOnlySpan<byte> oldHmtx,
        ReadOnlySpan<byte> hheaSpan,
        int numGlyphs,
        HashSet<ushort> keptGlyphs)
    {
        ushort numberOfHMetrics = BinaryPrimitives.ReadUInt16BigEndian(hheaSpan.Slice(34, 2));
        int effectiveHMetrics = Math.Min(numberOfHMetrics, numGlyphs);

        byte[] newHmtx = new byte[oldHmtx.Length];

        // Copy only kept glyphs + always preserve the last longHorMetric entry (shared by all gid >= effectiveHMetrics).
        int lastMetricGid = effectiveHMetrics - 1;
        if (lastMetricGid >= 0 && (lastMetricGid * 4) + 4 <= oldHmtx.Length)
        {
            oldHmtx.Slice(lastMetricGid * 4, 4).CopyTo(newHmtx.AsSpan(lastMetricGid * 4, 4));
        }

        int lsbBase = effectiveHMetrics * 4;
        foreach (ushort gid in keptGlyphs)
        {
            if (gid < effectiveHMetrics)
            {
                int off = gid * 4;
                if (off + 4 <= oldHmtx.Length)
                {
                    oldHmtx.Slice(off, 4).CopyTo(newHmtx.AsSpan(off, 4));
                }
            }
            else
            {
                int off = lsbBase + ((gid - effectiveHMetrics) * 2);
                if (off + 2 <= oldHmtx.Length)
                {
                    oldHmtx.Slice(off, 2).CopyTo(newHmtx.AsSpan(off, 2));
                }
            }
        }

        return newHmtx;
    }

    /// <summary>
    /// Emits a compact 32-byte OpenType <c>post</c> Format 3.0 table (no PostScript glyph name array).
    /// </summary>
    private static byte[] BuildMinimalPostV3(TrueTypeFontData data)
    {
        byte[] post = new byte[32];
        BinaryPrimitives.WriteUInt32BigEndian(post.AsSpan(0, 4), 0x00030000); // Version 3.0
        int fixedItalic = (int)Math.Round(data.ItalicAngle * 65536.0, MidpointRounding.AwayFromZero);
        BinaryPrimitives.WriteInt32BigEndian(post.AsSpan(4, 4), fixedItalic);
        BinaryPrimitives.WriteUInt32BigEndian(post.AsSpan(12, 4), data.IsFixedPitch ? 1u : 0u);
        return post;
    }

    /// <summary>
    /// Computes a deterministic ISO 32000-1 §9.6.4 6-uppercase-letter ASCII subset tag (e.g. <c>KQXBMN</c>)
    /// from the font's PostScript name and sorted kept glyph set.
    /// </summary>
    private static string ComputeDeterministicSubsetTag(string postScriptName, HashSet<ushort> keptGlyphs)
    {
        ushort[] sorted = keptGlyphs.Order().ToArray();
        byte[] input = new byte[Encoding.ASCII.GetByteCount(postScriptName) + (sorted.Length * 2)];
        int offset = Encoding.ASCII.GetBytes(postScriptName, input);

        for (int i = 0; i < sorted.Length; i++)
        {
            BinaryPrimitives.WriteUInt16BigEndian(input.AsSpan(offset + (i * 2), 2), sorted[i]);
        }

        Span<byte> hash = stackalloc byte[32];
        SHA256.HashData(input, hash);

        Span<char> tag = stackalloc char[6];
        for (int i = 0; i < 6; i++)
        {
            tag[i] = (char)('A' + (hash[i] % 26));
        }

        return new string(tag);
    }

    private static int Align4(int length) => (length + 3) & ~3;
}
