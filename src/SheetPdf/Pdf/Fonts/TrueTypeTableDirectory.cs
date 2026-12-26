using System.Buffers.Binary;
using System.Text;

namespace SheetPdf.Pdf.Fonts;

/// <summary>
/// SFNT table directory record inside a TrueType (<c>.ttf</c>) or TrueType Collection (<c>.ttc</c>) binary.
/// </summary>
internal readonly record struct TrueTypeTableRecord(string Tag, uint Checksum, int Offset, int Length);

/// <summary>
/// Parses SFNT and TrueType Collection (<c>ttcf</c>) headers, validates TrueType vs OpenType CFF (<c>OTTO</c>),
/// and assembles standalone valid SFNT <c>.ttf</c> byte payloads for PDF <c>/FontFile2</c> embedding.
/// </summary>
internal static class TrueTypeTableDirectory
{
    private const uint SfntTrueTypeWindows = 0x00010000;
    private const uint SfntTrueTypeApple = 0x74727565;   // 'true'
    private const uint SfntOpenTypeCff = 0x4F54544F;     // 'OTTO'
    private const uint TtcTag = 0x74746366;              // 'ttcf'
    private const uint HeadChecksumMagic = 0xB1B0AFBA;

    /// <summary>
    /// Returns the starting byte offset of each face inside a <c>.ttf</c> (1 face at offset 0)
    /// or <c>.ttc</c> collection (N faces).
    /// </summary>
    public static int[] ReadFaceOffsets(ReadOnlySpan<byte> fontBytes)
    {
        if (fontBytes.Length < 12)
        {
            throw new InvalidDataException("Font buffer is too small to contain a valid SFNT or TTC header.");
        }

        var reader = new BigEndianReader(fontBytes);
        uint signature = reader.ReadUInt32();

        if (signature == SfntOpenTypeCff)
        {
            throw new NotSupportedException(
                "OpenType CFF/PostScript outline fonts ('OTTO', typically .otf) are not supported. " +
                "Please supply a TrueType outline font (.ttf or .ttc).");
        }

        if (signature is SfntTrueTypeWindows or SfntTrueTypeApple)
        {
            return [0];
        }

        if (signature == TtcTag)
        {
            uint majorMinor = reader.ReadUInt32();
            if (majorMinor is not 0x00010000 and not 0x00020000)
            {
                throw new InvalidDataException($"Unsupported TrueType Collection (ttcf) version 0x{majorMinor:X8}.");
            }

            uint numFonts = reader.ReadUInt32();
            if (numFonts == 0 || numFonts > 1024)
            {
                throw new InvalidDataException($"Invalid TrueType Collection face count: {numFonts}.");
            }

            int[] offsets = new int[numFonts];
            for (int i = 0; i < offsets.Length; i++)
            {
                uint offset = reader.ReadUInt32();
                if (offset >= (uint)fontBytes.Length)
                {
                    throw new InvalidDataException(
                        $"TrueType Collection face {i} offset {offset} exceeds file length {fontBytes.Length}.");
                }

                offsets[i] = (int)offset;
            }

            return offsets;
        }

        throw new InvalidDataException(
            $"Unrecognized font signature 0x{signature:X8}. Expected TrueType (.ttf) or TrueType Collection (.ttc).");
    }

    /// <summary>
    /// Parses the SFNT table directory for the face starting at <paramref name="faceOffset"/>.
    /// </summary>
    public static Dictionary<string, TrueTypeTableRecord> ReadTables(ReadOnlySpan<byte> fontBytes, int faceOffset)
    {
        var reader = new BigEndianReader(fontBytes, faceOffset);
        uint sfntVersion = reader.ReadUInt32();

        if (sfntVersion == SfntOpenTypeCff)
        {
            throw new NotSupportedException(
                "OpenType CFF/PostScript outline fonts ('OTTO') inside collections are not supported. " +
                "Please supply a TrueType outline font (.ttf or .ttc).");
        }

        if (sfntVersion is not SfntTrueTypeWindows and not SfntTrueTypeApple)
        {
            throw new InvalidDataException(
                $"Unsupported SFNT face version 0x{sfntVersion:X8} at offset {faceOffset}.");
        }

        ushort numTables = reader.ReadUInt16();
        if (numTables == 0)
        {
            throw new InvalidDataException("TrueType font face contains zero SFNT tables.");
        }

        // Skip searchRange (2), entrySelector (2), rangeShift (2).
        reader.Skip(6);

        var tables = new Dictionary<string, TrueTypeTableRecord>(numTables, StringComparer.Ordinal);
        for (int i = 0; i < numTables; i++)
        {
            string tag = reader.ReadTag();
            uint checksum = reader.ReadUInt32();
            uint offsetU32 = reader.ReadUInt32();
            uint lengthU32 = reader.ReadUInt32();

            if (offsetU32 > int.MaxValue || lengthU32 > int.MaxValue || (long)offsetU32 + lengthU32 > fontBytes.Length)
            {
                throw new InvalidDataException(
                    $"TrueType table '{tag}' (offset={offsetU32}, length={lengthU32}) exceeds font buffer length {fontBytes.Length}.");
            }

            tables[tag] = new TrueTypeTableRecord(tag, checksum, (int)offsetU32, (int)lengthU32);
        }

        return tables;
    }

    /// <summary>
    /// Extracts a single face from a <c>.ttc</c> (or normalizes a <c>.ttf</c>) into a standalone,
    /// OpenType-compliant <c>.ttf</c> byte array suitable for PDF <c>/FontFile2</c> streams.
    /// Drops any <c>DSIG</c> digital signature table invalidated by repacking.
    /// </summary>
    public static byte[] ExtractStandaloneTtf(
        byte[] sourceBytes,
        IReadOnlyDictionary<string, TrueTypeTableRecord> tables)
    {
        var ordered = new List<(string Tag, ReadOnlyMemory<byte> Data)>(tables.Count);

        foreach (TrueTypeTableRecord rec in tables.Values.OrderBy(static t => t.Tag, StringComparer.Ordinal))
        {
            if (string.Equals(rec.Tag, "DSIG", StringComparison.Ordinal))
            {
                continue;
            }

            ordered.Add((rec.Tag, new ReadOnlyMemory<byte>(sourceBytes, rec.Offset, rec.Length)));
        }

        return AssembleTtf(ordered);
    }

    /// <summary>
    /// Assembles a sorted set of raw TrueType tables into a complete, checksum-valid SFNT <c>.ttf</c> binary.
    /// Shared by both <c>.ttc</c> face extraction (Step 2.2) and glyph subsetting (Step 2.3).
    /// </summary>
    public static byte[] AssembleTtf(IReadOnlyList<(string Tag, ReadOnlyMemory<byte> Data)> tables)
    {
        if (tables.Count == 0)
        {
            throw new ArgumentException("At least one SFNT table is required.", nameof(tables));
        }

        var sorted = tables.OrderBy(static t => t.Tag, StringComparer.Ordinal).ToList();
        int numTables = sorted.Count;
        int headerAndDirLength = 12 + (numTables * 16);

        int totalSize = headerAndDirLength;
        foreach ((_, ReadOnlyMemory<byte> data) in sorted)
        {
            totalSize += Align4(data.Length);
        }

        byte[] output = new byte[totalSize];

        // Compute OpenType SFNT header fields: searchRange, entrySelector, rangeShift.
        int maxPowerOf2 = 1;
        int entrySelector = 0;
        while ((maxPowerOf2 << 1) <= numTables)
        {
            maxPowerOf2 <<= 1;
            entrySelector++;
        }

        ushort searchRange = (ushort)(maxPowerOf2 * 16);
        ushort rangeShift = (ushort)((numTables * 16) - searchRange);

        BinaryPrimitives.WriteUInt32BigEndian(output.AsSpan(0, 4), SfntTrueTypeWindows);
        BinaryPrimitives.WriteUInt16BigEndian(output.AsSpan(4, 2), (ushort)numTables);
        BinaryPrimitives.WriteUInt16BigEndian(output.AsSpan(6, 2), searchRange);
        BinaryPrimitives.WriteUInt16BigEndian(output.AsSpan(8, 2), (ushort)entrySelector);
        BinaryPrimitives.WriteUInt16BigEndian(output.AsSpan(10, 2), rangeShift);

        int dataOffset = headerAndDirLength;
        int headTableOffset = -1;

        for (int i = 0; i < numTables; i++)
        {
            (string tag, ReadOnlyMemory<byte> data) = sorted[i];
            ReadOnlySpan<byte> span = data.Span;

            if (tag.Length != 4)
            {
                throw new ArgumentException($"SFNT table tag '{tag}' must be exactly 4 ASCII characters.", nameof(tables));
            }

            span.CopyTo(output.AsSpan(dataOffset, span.Length));

            if (string.Equals(tag, "head", StringComparison.Ordinal))
            {
                headTableOffset = dataOffset;
                if (span.Length >= 12)
                {
                    // Per OpenType spec, head.checkSumAdjustment must be zeroed prior to checksum calculation.
                    BinaryPrimitives.WriteUInt32BigEndian(output.AsSpan(dataOffset + 8, 4), 0);
                }
            }

            uint tableChecksum = ComputeTableChecksum(output.AsSpan(dataOffset, Align4(span.Length)));

            int recordOffset = 12 + (i * 16);
            Encoding.ASCII.GetBytes(tag, output.AsSpan(recordOffset, 4));
            BinaryPrimitives.WriteUInt32BigEndian(output.AsSpan(recordOffset + 4, 4), tableChecksum);
            BinaryPrimitives.WriteUInt32BigEndian(output.AsSpan(recordOffset + 8, 4), (uint)dataOffset);
            BinaryPrimitives.WriteUInt32BigEndian(output.AsSpan(recordOffset + 12, 4), (uint)span.Length);

            dataOffset += Align4(span.Length);
        }

        if (headTableOffset >= 0 && headTableOffset + 12 <= output.Length)
        {
            uint wholeFileChecksum = ComputeTableChecksum(output);
            uint adjustment = unchecked(HeadChecksumMagic - wholeFileChecksum);
            BinaryPrimitives.WriteUInt32BigEndian(output.AsSpan(headTableOffset + 8, 4), adjustment);
        }

        return output;
    }

    private static int Align4(int length) => (length + 3) & ~3;

    private static uint ComputeTableChecksum(ReadOnlySpan<byte> paddedTable)
    {
        uint sum = 0;
        int i = 0;
        for (; i + 4 <= paddedTable.Length; i += 4)
        {
            sum = unchecked(sum + BinaryPrimitives.ReadUInt32BigEndian(paddedTable.Slice(i, 4)));
        }

        if (i < paddedTable.Length)
        {
            uint tail = 0;
            for (int j = 0; j < paddedTable.Length - i; j++)
            {
                tail |= (uint)paddedTable[i + j] << (24 - (8 * j));
            }

            sum = unchecked(sum + tail);
        }

        return sum;
    }
}
