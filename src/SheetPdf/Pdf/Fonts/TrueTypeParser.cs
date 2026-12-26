using System.Text;

namespace SheetPdf.Pdf.Fonts;

/// <summary>
/// Parsed in-memory TrueType font face metadata, metrics, advance widths (<c>hmtx</c>), and Unicode character map (<c>cmap</c>).
/// </summary>
internal sealed class TrueTypeFontData
{
    private byte[]? _standaloneTtfCache;

    public required byte[] SourceBytes { get; init; }
    public required bool IsCollection { get; init; }
    public required int FaceIndex { get; init; }
    public required IReadOnlyDictionary<string, TrueTypeTableRecord> Tables { get; init; }

    public required string FamilyName { get; init; }
    public required string SubfamilyName { get; init; }
    public required string FullName { get; init; }
    public required string PostScriptName { get; init; }

    public required int UnitsPerEm { get; init; }
    public required short XMin { get; init; }
    public required short YMin { get; init; }
    public required short XMax { get; init; }
    public required short YMax { get; init; }
    public required short IndexToLocFormat { get; init; }

    public required short Ascent { get; init; }
    public required short Descent { get; init; }
    public required short LineGap { get; init; }
    public required short CapHeight { get; init; }
    public required double ItalicAngle { get; init; }
    public required bool IsBold { get; init; }
    public required bool IsItalic { get; init; }
    public required bool IsFixedPitch { get; init; }

    public required int NumGlyphs { get; init; }
    public required ushort[] AdvanceWidths { get; init; }
    public required TrueTypeCmap Cmap { get; init; }

    /// <summary>
    /// Converts a metric value from the font's native <see cref="UnitsPerEm"/> scale to PDF's 1000-unit glyph space.
    /// </summary>
    public int ToPdfUnits(int fontUnits)
        => (int)Math.Round(fontUnits * 1000.0 / UnitsPerEm, MidpointRounding.AwayFromZero);

    /// <summary>
    /// Returns a standalone SFNT <c>.ttf</c> byte array for PDF <c>/FontFile2</c> embedding.
    /// For single-face <c>.ttf</c> inputs this returns the original bytes directly; for <c>.ttc</c> collections
    /// this extracts and caches the single selected face.
    /// </summary>
    public byte[] GetStandaloneTtfBytes()
    {
        if (!IsCollection)
        {
            return SourceBytes;
        }

        byte[]? cached = Volatile.Read(ref _standaloneTtfCache);
        if (cached is not null)
        {
            return cached;
        }

        byte[] extracted = TrueTypeTableDirectory.ExtractStandaloneTtf(SourceBytes, Tables);
        Volatile.Write(ref _standaloneTtfCache, extracted);
        return extracted;
    }
}

/// <summary>
/// Fast binary-search Unicode code point to TrueType Glyph ID mapper supporting <c>cmap</c> Format 4 (BMP) and Format 12 (Full Unicode).
/// </summary>
internal sealed class TrueTypeCmap
{
    private readonly Format4Segment[]? _format4Segments;
    private readonly byte[]? _format4Subtable;
    private readonly Format12Group[]? _format12Groups;
    private readonly int _numGlyphs;

    private TrueTypeCmap(
        Format4Segment[]? format4Segments,
        byte[]? format4Subtable,
        Format12Group[]? format12Groups,
        int numGlyphs)
    {
        _format4Segments = format4Segments;
        _format4Subtable = format4Subtable;
        _format12Groups = format12Groups;
        _numGlyphs = numGlyphs;
    }

    public static TrueTypeCmap FromFormat4(Format4Segment[] segments, byte[] subtableSlice, int numGlyphs)
        => new(segments, subtableSlice, null, numGlyphs);

    public static TrueTypeCmap FromFormat12(Format12Group[] groups, int numGlyphs)
        => new(null, null, groups, numGlyphs);

    public ushort MapCodePoint(int codePoint)
    {
        if (codePoint < 0 || codePoint > 0x10FFFF)
        {
            return 0;
        }

        if (_format12Groups is not null)
        {
            return MapFormat12(codePoint);
        }

        if (_format4Segments is not null && codePoint <= 0xFFFF)
        {
            return MapFormat4((ushort)codePoint);
        }

        return 0;
    }

    private ushort MapFormat12(int codePoint)
    {
        Format12Group[] groups = _format12Groups!;
        int lo = 0;
        int hi = groups.Length - 1;
        uint cp = (uint)codePoint;

        while (lo <= hi)
        {
            int mid = lo + ((hi - lo) >> 1);
            Format12Group g = groups[mid];

            if (cp < g.StartCharCode)
            {
                hi = mid - 1;
            }
            else if (cp > g.EndCharCode)
            {
                lo = mid + 1;
            }
            else
            {
                uint gid = g.StartGlyphId + (cp - g.StartCharCode);
                return gid < (uint)_numGlyphs ? (ushort)gid : (ushort)0;
            }
        }

        return 0;
    }

    private ushort MapFormat4(ushort codePoint)
    {
        Format4Segment[] segs = _format4Segments!;
        int lo = 0;
        int hi = segs.Length - 1;

        while (lo <= hi)
        {
            int mid = lo + ((hi - lo) >> 1);
            Format4Segment s = segs[mid];

            if (codePoint < s.StartCode)
            {
                hi = mid - 1;
            }
            else if (codePoint > s.EndCode)
            {
                lo = mid + 1;
            }
            else
            {
                if (s.IdRangeOffset == 0)
                {
                    ushort gid = unchecked((ushort)(codePoint + s.IdDelta));
                    return gid < _numGlyphs ? gid : (ushort)0;
                }

                int glyphAddr = s.IdRangeOffsetFieldOffset + s.IdRangeOffset + (2 * (codePoint - s.StartCode));
                byte[] sub = _format4Subtable!;
                if (glyphAddr < 0 || glyphAddr + 2 > sub.Length)
                {
                    return 0;
                }

                ushort rawGid = (ushort)((sub[glyphAddr] << 8) | sub[glyphAddr + 1]);
                if (rawGid == 0)
                {
                    return 0;
                }

                ushort adjusted = unchecked((ushort)(rawGid + s.IdDelta));
                return adjusted < _numGlyphs ? adjusted : (ushort)0;
            }
        }

        return 0;
    }

    internal readonly record struct Format4Segment(
        ushort StartCode,
        ushort EndCode,
        short IdDelta,
        ushort IdRangeOffset,
        int IdRangeOffsetFieldOffset);

    internal readonly record struct Format12Group(
        uint StartCharCode,
        uint EndCharCode,
        uint StartGlyphId);
}

/// <summary>
/// Pure C# Big-Endian TrueType (<c>.ttf</c>/<c>.ttc</c>) table parser reading <c>head</c>, <c>hhea</c>,
/// <c>maxp</c>, <c>hmtx</c>, <c>cmap</c> (Format 4 &amp; 12), <c>name</c>, <c>OS/2</c>, and <c>post</c>.
/// </summary>
internal static class TrueTypeParser
{
    public static TrueTypeFontData ParseFace(byte[] fontBytes, int faceIndex = 0)
    {
        ArgumentNullException.ThrowIfNull(fontBytes);

        int[] faceOffsets = TrueTypeTableDirectory.ReadFaceOffsets(fontBytes);
        if (faceIndex < 0 || faceIndex >= faceOffsets.Length)
        {
            throw new ArgumentOutOfRangeException(
                nameof(faceIndex),
                faceIndex,
                $"Font face index must be between 0 and {faceOffsets.Length - 1}.");
        }

        bool isCollection = faceOffsets.Length > 1 || (fontBytes.Length >= 4 && Encoding.ASCII.GetString(fontBytes, 0, 4) == "ttcf");
        Dictionary<string, TrueTypeTableRecord> tables = TrueTypeTableDirectory.ReadTables(fontBytes, faceOffsets[faceIndex]);

        HeadTable head = ParseHead(fontBytes, GetRequiredTable(tables, "head"));
        HheaTable hhea = ParseHhea(fontBytes, GetRequiredTable(tables, "hhea"));
        int numGlyphs = ParseMaxp(fontBytes, GetRequiredTable(tables, "maxp"));
        ushort[] advanceWidths = ParseHmtx(fontBytes, GetRequiredTable(tables, "hmtx"), hhea.NumberOfHMetrics, numGlyphs);
        TrueTypeCmap cmap = ParseCmap(fontBytes, GetRequiredTable(tables, "cmap"), numGlyphs);

        Os2Table? os2 = tables.TryGetValue("OS/2", out TrueTypeTableRecord os2Rec)
            ? ParseOs2(fontBytes, os2Rec)
            : null;

        PostTable? post = tables.TryGetValue("post", out TrueTypeTableRecord postRec)
            ? ParsePost(fontBytes, postRec)
            : null;

        NameTable names = tables.TryGetValue("name", out TrueTypeTableRecord nameRec)
            ? ParseName(fontBytes, nameRec)
            : new NameTable("Unknown", "Regular", "Unknown", "Unknown");

        // Resolve vertical metrics: prefer OS/2 typographic metrics when USE_TYPO_METRICS (bit 7) is set,
        // otherwise fall back cleanly to hhea metrics.
        short ascent = hhea.Ascent;
        short descent = hhea.Descent;
        short lineGap = hhea.LineGap;
        if (os2 is { } os2Val && (os2Val.FsSelection & 0x0080) != 0 && os2Val.TypoAscender > 0)
        {
            ascent = os2Val.TypoAscender;
            descent = os2Val.TypoDescender;
            lineGap = os2Val.TypoLineGap;
        }

        short capHeight = os2 is { CapHeight: > 0 } os2Cap
            ? os2Cap.CapHeight
            : (short)Math.Round(ascent * 0.72, MidpointRounding.AwayFromZero);

        bool isBold = (head.MacStyle & 0x01) != 0
            || (os2 is { } os2Bold && (os2Bold.WeightClass >= 700 || (os2Bold.FsSelection & 0x20) != 0));
        bool isItalic = (head.MacStyle & 0x02) != 0
            || (os2 is { } os2Italic && (os2Italic.FsSelection & 0x01) != 0)
            || (post is { } postItalic && Math.Abs(postItalic.ItalicAngle) > 0.01);
        bool isFixedPitch = post is { IsFixedPitch: true };

        string psName = SanitizePostScriptName(
            !string.IsNullOrWhiteSpace(names.PostScriptName) ? names.PostScriptName : names.FamilyName);

        return new TrueTypeFontData
        {
            SourceBytes = fontBytes,
            IsCollection = isCollection,
            FaceIndex = faceIndex,
            Tables = tables,
            FamilyName = names.FamilyName,
            SubfamilyName = names.SubfamilyName,
            FullName = names.FullName,
            PostScriptName = psName,
            UnitsPerEm = head.UnitsPerEm,
            XMin = head.XMin,
            YMin = head.YMin,
            XMax = head.XMax,
            YMax = head.YMax,
            IndexToLocFormat = head.IndexToLocFormat,
            Ascent = ascent,
            Descent = descent,
            LineGap = lineGap,
            CapHeight = capHeight,
            ItalicAngle = post?.ItalicAngle ?? 0.0,
            IsBold = isBold,
            IsItalic = isItalic,
            IsFixedPitch = isFixedPitch,
            NumGlyphs = numGlyphs,
            AdvanceWidths = advanceWidths,
            Cmap = cmap
        };
    }

    private static TrueTypeTableRecord GetRequiredTable(
        Dictionary<string, TrueTypeTableRecord> tables,
        string tag)
    {
        if (!tables.TryGetValue(tag, out TrueTypeTableRecord record))
        {
            throw new InvalidDataException($"TrueType font is missing required table '{tag}'.");
        }

        return record;
    }

    private static HeadTable ParseHead(ReadOnlySpan<byte> fontBytes, TrueTypeTableRecord rec)
    {
        if (rec.Length < 54)
        {
            throw new InvalidDataException($"TrueType 'head' table is too short ({rec.Length} bytes).");
        }

        var r = new BigEndianReader(fontBytes.Slice(rec.Offset, rec.Length));
        r.Skip(12); // majorVersion(2), minorVersion(2), fontRevision(4), checkSumAdjustment(4)
        uint magic = r.ReadUInt32();
        if (magic != 0x5F0F3CF5)
        {
            throw new InvalidDataException($"Invalid TrueType 'head' magic number 0x{magic:X8}.");
        }

        r.Skip(2); // flags
        ushort unitsPerEm = r.ReadUInt16();
        if (unitsPerEm == 0)
        {
            throw new InvalidDataException("TrueType 'head' table has invalid unitsPerEm = 0.");
        }

        r.Skip(16); // created(8), modified(8)
        short xMin = r.ReadInt16();
        short yMin = r.ReadInt16();
        short xMax = r.ReadInt16();
        short yMax = r.ReadInt16();
        ushort macStyle = r.ReadUInt16();
        r.Skip(4); // lowestRecPPEM(2), fontDirectionHint(2)
        short indexToLocFormat = r.ReadInt16();

        return new HeadTable(unitsPerEm, xMin, yMin, xMax, yMax, macStyle, indexToLocFormat);
    }

    private static HheaTable ParseHhea(ReadOnlySpan<byte> fontBytes, TrueTypeTableRecord rec)
    {
        if (rec.Length < 36)
        {
            throw new InvalidDataException($"TrueType 'hhea' table is too short ({rec.Length} bytes).");
        }

        var r = new BigEndianReader(fontBytes.Slice(rec.Offset, rec.Length));
        r.Skip(4); // majorVersion(2), minorVersion(2)
        short ascent = r.ReadInt16();
        short descent = r.ReadInt16();
        short lineGap = r.ReadInt16();
        r.Skip(24); // advanceWidthMax..metricDataFormat (12 x int16/uint16 = 24 bytes)
        ushort numberOfHMetrics = r.ReadUInt16();

        if (numberOfHMetrics == 0)
        {
            throw new InvalidDataException("TrueType 'hhea' table has numberOfHMetrics = 0.");
        }

        return new HheaTable(ascent, descent, lineGap, numberOfHMetrics);
    }

    private static int ParseMaxp(ReadOnlySpan<byte> fontBytes, TrueTypeTableRecord rec)
    {
        if (rec.Length < 6)
        {
            throw new InvalidDataException($"TrueType 'maxp' table is too short ({rec.Length} bytes).");
        }

        var r = new BigEndianReader(fontBytes.Slice(rec.Offset, rec.Length));
        r.Skip(4); // version
        ushort numGlyphs = r.ReadUInt16();
        if (numGlyphs == 0)
        {
            throw new InvalidDataException("TrueType 'maxp' table has numGlyphs = 0.");
        }

        return numGlyphs;
    }

    private static ushort[] ParseHmtx(
        ReadOnlySpan<byte> fontBytes,
        TrueTypeTableRecord rec,
        int numberOfHMetrics,
        int numGlyphs)
    {
        int effectiveMetrics = Math.Min(numberOfHMetrics, numGlyphs);
        if (rec.Length < effectiveMetrics * 4)
        {
            throw new InvalidDataException(
                $"TrueType 'hmtx' table ({rec.Length} bytes) is shorter than expected for {effectiveMetrics} hMetrics.");
        }

        var r = new BigEndianReader(fontBytes.Slice(rec.Offset, rec.Length));
        ushort[] widths = new ushort[numGlyphs];
        ushort lastAdvance = 0;

        for (int i = 0; i < effectiveMetrics; i++)
        {
            lastAdvance = r.ReadUInt16();
            r.Skip(2); // leftSideBearing
            widths[i] = lastAdvance;
        }

        for (int i = effectiveMetrics; i < numGlyphs; i++)
        {
            widths[i] = lastAdvance;
        }

        return widths;
    }

    private static TrueTypeCmap ParseCmap(ReadOnlySpan<byte> fontBytes, TrueTypeTableRecord rec, int numGlyphs)
    {
        ReadOnlySpan<byte> cmapSpan = fontBytes.Slice(rec.Offset, rec.Length);
        var r = new BigEndianReader(cmapSpan);
        r.Skip(2); // version
        ushort numSubtables = r.ReadUInt16();

        int bestFormat12Offset = -1;
        int bestFormat12Priority = -1;
        int bestFormat4Offset = -1;
        int bestFormat4Priority = -1;

        for (int i = 0; i < numSubtables; i++)
        {
            ushort platformId = r.ReadUInt16();
            ushort encodingId = r.ReadUInt16();
            uint subtableOffsetU32 = r.ReadUInt32();

            if (subtableOffsetU32 + 2 > (uint)cmapSpan.Length)
            {
                continue;
            }

            int subOffset = (int)subtableOffsetU32;
            ushort format = r.ReadUInt16At(subOffset);

            if (format == 12)
            {
                int priority = (platformId, encodingId) switch
                {
                    (3, 10) => 100, // Windows Unicode full repertoire
                    (0, 4) => 90,   // Unicode 2.0+ full repertoire
                    (0, 6) => 80,
                    _ => 50
                };

                if (priority > bestFormat12Priority)
                {
                    bestFormat12Priority = priority;
                    bestFormat12Offset = subOffset;
                }
            }
            else if (format == 4)
            {
                int priority = (platformId, encodingId) switch
                {
                    (3, 1) => 100, // Windows Unicode BMP
                    (0, 3) => 90,  // Unicode 2.0+ BMP
                    (0, _) => 80,  // Any Unicode platform
                    _ => -1
                };

                if (priority > bestFormat4Priority)
                {
                    bestFormat4Priority = priority;
                    bestFormat4Offset = subOffset;
                }
            }
        }

        if (bestFormat12Offset >= 0)
        {
            return ParseCmapFormat12(cmapSpan.Slice(bestFormat12Offset), numGlyphs);
        }

        if (bestFormat4Offset >= 0)
        {
            return ParseCmapFormat4(cmapSpan.Slice(bestFormat4Offset), numGlyphs);
        }

        throw new InvalidDataException("TrueType 'cmap' table does not contain a supported Unicode subtable (Format 4 or Format 12).");
    }

    private static TrueTypeCmap ParseCmapFormat12(ReadOnlySpan<byte> subtable, int numGlyphs)
    {
        var r = new BigEndianReader(subtable);
        r.Skip(2); // format (12)
        r.Skip(2); // reserved
        uint length = r.ReadUInt32();
        r.Skip(4); // language
        uint numGroups = r.ReadUInt32();

        if (length > (uint)subtable.Length || 16L + ((long)numGroups * 12) > subtable.Length)
        {
            throw new InvalidDataException("TrueType 'cmap' Format 12 subtable is truncated.");
        }

        var groups = new TrueTypeCmap.Format12Group[numGroups];
        for (int i = 0; i < groups.Length; i++)
        {
            uint startCharCode = r.ReadUInt32();
            uint endCharCode = r.ReadUInt32();
            uint startGlyphId = r.ReadUInt32();
            groups[i] = new TrueTypeCmap.Format12Group(startCharCode, endCharCode, startGlyphId);
        }

        return TrueTypeCmap.FromFormat12(groups, numGlyphs);
    }

    private static TrueTypeCmap ParseCmapFormat4(ReadOnlySpan<byte> subtable, int numGlyphs)
    {
        var r = new BigEndianReader(subtable);
        r.Skip(2); // format (4)
        ushort length = r.ReadUInt16();
        if (length > subtable.Length || length < 16)
        {
            throw new InvalidDataException($"Invalid TrueType 'cmap' Format 4 subtable length {length}.");
        }

        byte[] ownedSlice = subtable.Slice(0, length).ToArray();
        r.Skip(2); // language
        ushort segCountX2 = r.ReadUInt16();
        int segCount = segCountX2 / 2;
        r.Skip(6); // searchRange, entrySelector, rangeShift

        ushort[] endCodes = new ushort[segCount];
        for (int i = 0; i < segCount; i++)
        {
            endCodes[i] = r.ReadUInt16();
        }

        r.Skip(2); // reservedPad

        ushort[] startCodes = new ushort[segCount];
        for (int i = 0; i < segCount; i++)
        {
            startCodes[i] = r.ReadUInt16();
        }

        short[] idDeltas = new short[segCount];
        for (int i = 0; i < segCount; i++)
        {
            idDeltas[i] = r.ReadInt16();
        }

        var segments = new List<TrueTypeCmap.Format4Segment>(segCount);
        for (int i = 0; i < segCount; i++)
        {
            int fieldOffset = r.Position;
            ushort idRangeOffset = r.ReadUInt16();

            if ((startCodes[i] == 0xFFFF && endCodes[i] == 0xFFFF) || startCodes[i] > endCodes[i])
            {
                continue;
            }

            segments.Add(new TrueTypeCmap.Format4Segment(
                startCodes[i],
                endCodes[i],
                idDeltas[i],
                idRangeOffset,
                fieldOffset));
        }

        return TrueTypeCmap.FromFormat4(segments.ToArray(), ownedSlice, numGlyphs);
    }

    private static Os2Table? ParseOs2(ReadOnlySpan<byte> fontBytes, TrueTypeTableRecord rec)
    {
        if (rec.Length < 78)
        {
            return null;
        }

        var r = new BigEndianReader(fontBytes.Slice(rec.Offset, rec.Length));
        ushort version = r.ReadUInt16();
        r.Skip(2); // xAvgCharWidth
        ushort weightClass = r.ReadUInt16();
        r.Skip(56); // widthClass..panose..ulUnicodeRange..achVendID -> reaches offset 62
        ushort fsSelection = r.ReadUInt16();
        r.Skip(4); // usFirstCharIndex, usLastCharIndex -> reaches offset 68
        short typoAscender = r.ReadInt16();
        short typoDescender = r.ReadInt16();
        short typoLineGap = r.ReadInt16();
        r.Skip(4); // usWinAscent, usWinDescent -> reaches offset 78

        short capHeight = 0;
        if (version >= 2 && rec.Length >= 90)
        {
            r.Skip(10); // ulCodePageRange1(4), ulCodePageRange2(4), sxHeight(2) -> offset 88
            capHeight = r.ReadInt16();
        }

        return new Os2Table(weightClass, fsSelection, typoAscender, typoDescender, typoLineGap, capHeight);
    }

    private static PostTable? ParsePost(ReadOnlySpan<byte> fontBytes, TrueTypeTableRecord rec)
    {
        if (rec.Length < 16)
        {
            return null;
        }

        var r = new BigEndianReader(fontBytes.Slice(rec.Offset, rec.Length));
        r.Skip(4); // format
        double italicAngle = r.ReadFixed16Dot16();
        r.Skip(4); // underlinePosition(2), underlineThickness(2)
        uint isFixedPitch = r.ReadUInt32();

        return new PostTable(italicAngle, isFixedPitch != 0);
    }

    private static NameTable ParseName(ReadOnlySpan<byte> fontBytes, TrueTypeTableRecord rec)
    {
        ReadOnlySpan<byte> span = fontBytes.Slice(rec.Offset, rec.Length);
        if (span.Length < 6)
        {
            return new NameTable("Unknown", "Regular", "Unknown", "Unknown");
        }

        var r = new BigEndianReader(span);
        r.Skip(2); // format
        ushort count = r.ReadUInt16();
        ushort stringOffset = r.ReadUInt16();

        var bestNames = new Dictionary<ushort, (int Priority, string Value)>();

        for (int i = 0; i < count; i++)
        {
            if (r.Remaining < 12)
            {
                break;
            }

            ushort platformId = r.ReadUInt16();
            ushort encodingId = r.ReadUInt16();
            ushort languageId = r.ReadUInt16();
            ushort nameId = r.ReadUInt16();
            ushort length = r.ReadUInt16();
            ushort offset = r.ReadUInt16();

            if (nameId is not (1 or 2 or 4 or 6 or 16 or 17))
            {
                continue;
            }

            int absOffset = stringOffset + offset;
            if (absOffset < 0 || absOffset + length > span.Length)
            {
                continue;
            }

            string? decoded = DecodeNameRecord(span.Slice(absOffset, length), platformId, encodingId);
            string trimmed = decoded?.Trim('\0', ' ', '\t', '\r', '\n') ?? string.Empty;
            if (trimmed.Length == 0)
            {
                continue;
            }

            int priority = (platformId, encodingId, languageId) switch
            {
                (3, 1 or 10, 0x0409) => 100, // Windows Unicode English-US
                (3, 1 or 10, _) => 80,       // Windows Unicode other language
                (0, _, _) => 70,             // Unicode platform
                (1, 0, 0) => 60,             // Mac Roman English
                (1, 0, _) => 50,
                _ => 10
            };

            if (!bestNames.TryGetValue(nameId, out (int Priority, string Value) existing) || priority > existing.Priority)
            {
                bestNames[nameId] = (priority, trimmed);
            }
        }

        bool hasTypographicFamily = bestNames.TryGetValue(16, out var typoFam);
        string family = hasTypographicFamily
            ? typoFam.Value
            : (bestNames.TryGetValue(1, out var fam) ? fam.Value : "Unknown");
        string subfamily = hasTypographicFamily && bestNames.TryGetValue(17, out var typoSub)
            ? typoSub.Value
            : (bestNames.TryGetValue(2, out var sub) ? sub.Value : "Regular");
        string fullName = bestNames.TryGetValue(4, out var full) ? full.Value : family;
        string psName = bestNames.TryGetValue(6, out var ps) ? ps.Value : family;

        return new NameTable(family, subfamily, fullName, psName);
    }

    private static string? DecodeNameRecord(ReadOnlySpan<byte> bytes, ushort platformId, ushort encodingId)
    {
        if (bytes.Length == 0)
        {
            return null;
        }

        if (platformId == 3 && encodingId is 1 or 10)
        {
            return Encoding.BigEndianUnicode.GetString(bytes);
        }

        if (platformId == 0)
        {
            return Encoding.BigEndianUnicode.GetString(bytes);
        }

        if (platformId == 1 && encodingId == 0)
        {
            return Encoding.Latin1.GetString(bytes);
        }

        return null;
    }

    private static string SanitizePostScriptName(string raw)
    {
        var sb = new StringBuilder(raw.Length);
        foreach (char ch in raw)
        {
            // PDF Name objects cannot contain whitespace, delimiters ()<>[]{}/%, or non-ASCII characters without escaping.
            if (ch > 0x20 && ch <= 0x7E
                && ch is not ('(' or ')' or '<' or '>' or '[' or ']' or '{' or '}' or '/' or '%' or '#'))
            {
                sb.Append(ch);
            }
        }

        return sb.Length > 0 ? sb.ToString() : "SheetPdfFont";
    }

    private readonly record struct HeadTable(
        ushort UnitsPerEm,
        short XMin,
        short YMin,
        short XMax,
        short YMax,
        ushort MacStyle,
        short IndexToLocFormat);

    private readonly record struct HheaTable(
        short Ascent,
        short Descent,
        short LineGap,
        ushort NumberOfHMetrics);

    private readonly record struct Os2Table(
        ushort WeightClass,
        ushort FsSelection,
        short TypoAscender,
        short TypoDescender,
        short TypoLineGap,
        short CapHeight);

    private readonly record struct PostTable(
        double ItalicAngle,
        bool IsFixedPitch);

    private readonly record struct NameTable(
        string FamilyName,
        string SubfamilyName,
        string FullName,
        string PostScriptName);
}
