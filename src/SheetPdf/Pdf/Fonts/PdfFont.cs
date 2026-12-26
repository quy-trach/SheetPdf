using System.Text;
using SheetPdf.Pdf.Fonts;

namespace SheetPdf;

/// <summary>
/// Immutable, thread-safe TrueType (<c>.ttf</c> / <c>.ttc</c>) font loaded in pure C# for full Unicode PDF rendering
/// (Vietnamese, Traditional/Simplified Chinese, European scripts, and supplementary Unicode planes).
/// A single <see cref="PdfFont"/> instance can be reused safely across multiple pages and concurrent PDF renders.
/// </summary>
public sealed class PdfFont
{
    private PdfFont(TrueTypeFontData data)
    {
        Data = data;
    }

    internal TrueTypeFontData Data { get; }

    /// <summary>
    /// Gets the font family name (e.g., <c>Arial</c>, <c>Calibri</c>, <c>Microsoft JhengHei</c>).
    /// </summary>
    public string FamilyName => Data.FamilyName;

    /// <summary>
    /// Gets the font subfamily/style name (e.g., <c>Regular</c>, <c>Bold</c>, <c>Italic</c>).
    /// </summary>
    public string SubfamilyName => Data.SubfamilyName;

    /// <summary>
    /// Gets the full human-readable font name.
    /// </summary>
    public string FullName => Data.FullName;

    /// <summary>
    /// Gets the sanitized PostScript name used in PDF <c>/BaseFont</c> and <c>/FontName</c> dictionaries.
    /// </summary>
    public string PostScriptName => Data.PostScriptName;

    /// <summary>
    /// Gets a value indicating whether this font face is bold.
    /// </summary>
    public bool IsBold => Data.IsBold;

    /// <summary>
    /// Gets a value indicating whether this font face is italic or oblique.
    /// </summary>
    public bool IsItalic => Data.IsItalic;

    /// <summary>
    /// Gets a value indicating whether this font face is monospaced (fixed-pitch).
    /// </summary>
    public bool IsFixedPitch => Data.IsFixedPitch;

    /// <summary>
    /// Gets the font's design grid resolution (<c>head.unitsPerEm</c>, typically 1000 or 2048).
    /// </summary>
    public int UnitsPerEm => Data.UnitsPerEm;

    /// <summary>
    /// Gets the total number of glyphs defined in the font (<c>maxp.numGlyphs</c>).
    /// </summary>
    public int GlyphCount => Data.NumGlyphs;

    /// <summary>
    /// Gets the zero-based face index within a <c>.ttc</c> collection (always <c>0</c> for standalone <c>.ttf</c> files).
    /// </summary>
    public int FaceIndex => Data.FaceIndex;

    /// <summary>
    /// Loads a TrueType font face from a <c>.ttf</c> or <c>.ttc</c> file on disk.
    /// </summary>
    /// <param name="filePath">Path to the <c>.ttf</c> or <c>.ttc</c> file.</param>
    /// <param name="faceIndex">Zero-based face index for <c>.ttc</c> collections. Defaults to <c>0</c>.</param>
    public static PdfFont FromFile(string filePath, int faceIndex = 0)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        return FromBytes(File.ReadAllBytes(filePath), faceIndex);
    }

    /// <summary>
    /// Loads a TrueType font face from a readable stream containing <c>.ttf</c> or <c>.ttc</c> data.
    /// </summary>
    /// <param name="stream">Stream positioned at the beginning of the font payload.</param>
    /// <param name="faceIndex">Zero-based face index for <c>.ttc</c> collections. Defaults to <c>0</c>.</param>
    public static PdfFont FromStream(Stream stream, int faceIndex = 0)
    {
        ArgumentNullException.ThrowIfNull(stream);
        return FromBytes(ReadAllStreamBytes(stream), faceIndex);
    }

    /// <summary>
    /// Loads a TrueType font face from an in-memory <c>.ttf</c> or <c>.ttc</c> byte buffer.
    /// </summary>
    /// <param name="fontData">Raw TrueType binary bytes.</param>
    /// <param name="faceIndex">Zero-based face index for <c>.ttc</c> collections. Defaults to <c>0</c>.</param>
    public static PdfFont FromBytes(byte[] fontData, int faceIndex = 0)
    {
        ArgumentNullException.ThrowIfNull(fontData);
        byte[] copy = (byte[])fontData.Clone();
        return new PdfFont(TrueTypeParser.ParseFace(copy, faceIndex));
    }

    /// <summary>
    /// Loads all font faces contained in a <c>.ttc</c> TrueType Collection (or a single face for a <c>.ttf</c> file).
    /// </summary>
    public static IReadOnlyList<PdfFont> LoadCollection(string filePath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        return LoadCollection(File.ReadAllBytes(filePath));
    }

    /// <summary>
    /// Loads all font faces contained in a <c>.ttc</c> or <c>.ttf</c> stream.
    /// </summary>
    public static IReadOnlyList<PdfFont> LoadCollection(Stream stream)
    {
        ArgumentNullException.ThrowIfNull(stream);
        return LoadCollection(ReadAllStreamBytes(stream));
    }

    /// <summary>
    /// Loads all font faces contained in an in-memory <c>.ttc</c> or <c>.ttf</c> byte buffer.
    /// </summary>
    public static IReadOnlyList<PdfFont> LoadCollection(byte[] fontData)
    {
        ArgumentNullException.ThrowIfNull(fontData);
        byte[] sharedCopy = (byte[])fontData.Clone();
        int[] offsets = TrueTypeTableDirectory.ReadFaceOffsets(sharedCopy);

        var faces = new PdfFont[offsets.Length];
        for (int i = 0; i < offsets.Length; i++)
        {
            faces[i] = new PdfFont(TrueTypeParser.ParseFace(sharedCopy, i));
        }

        return faces;
    }

    /// <summary>
    /// Returns <see langword="true"/> if this font contains a non-<c>.notdef</c> glyph for the specified Unicode scalar value.
    /// </summary>
    public bool HasGlyph(int unicodeCodePoint) => Data.Cmap.MapCodePoint(unicodeCodePoint) != 0;

    /// <summary>
    /// Returns <see langword="true"/> if this font contains a non-<c>.notdef</c> glyph for the specified Unicode <see cref="Rune"/>.
    /// </summary>
    public bool HasGlyph(Rune rune) => HasGlyph(rune.Value);

    /// <summary>
    /// Maps a Unicode scalar value to its TrueType Glyph ID (<c>0</c> if missing / <c>.notdef</c>).
    /// </summary>
    public ushort GetGlyphId(int unicodeCodePoint) => Data.Cmap.MapCodePoint(unicodeCodePoint);

    /// <summary>
    /// Returns the font's typographic ascender height in PDF points at the specified <paramref name="fontSize"/>.
    /// </summary>
    public double GetAscent(double fontSize)
    {
        ValidateFontSize(fontSize);
        return Data.Ascent * fontSize / Data.UnitsPerEm;
    }

    /// <summary>
    /// Returns the font's typographic descender depth (typically negative) in PDF points at the specified <paramref name="fontSize"/>.
    /// </summary>
    public double GetDescent(double fontSize)
    {
        ValidateFontSize(fontSize);
        return Data.Descent * fontSize / Data.UnitsPerEm;
    }

    /// <summary>
    /// Returns the recommended single-line advance height in PDF points at the specified <paramref name="fontSize"/>.
    /// </summary>
    public double GetLineHeight(double fontSize)
    {
        ValidateFontSize(fontSize);
        return (Data.Ascent - Data.Descent + Data.LineGap) * fontSize / Data.UnitsPerEm;
    }

    /// <summary>
    /// Measures the exact advance width in PDF points of <paramref name="text"/> after Unicode NFC normalization,
    /// using the font's <c>hmtx</c> table.
    /// </summary>
    public double MeasureTextWidth(string text, double fontSize)
    {
        ArgumentNullException.ThrowIfNull(text);
        ValidateFontSize(fontSize);

        if (text.Length == 0)
        {
            return 0;
        }

        string normalized = NormalizeSingleLineText(text);
        long totalUnits = 0;

        foreach (Rune rune in normalized.EnumerateRunes())
        {
            ushort gid = Data.Cmap.MapCodePoint(rune.Value);
            totalUnits += Data.AdvanceWidths[gid];
        }

        return totalUnits * fontSize / Data.UnitsPerEm;
    }

    /// <summary>
    /// Normalizes input text to Unicode NFC (preventing decomposed Vietnamese accent breakage)
    /// and collapses single-line whitespace / control characters identically for measurement and rendering.
    /// </summary>
    internal static string NormalizeSingleLineText(string text)
    {
        string nfc = text.IsNormalized(NormalizationForm.FormC)
            ? text
            : text.Normalize(NormalizationForm.FormC);

        bool needsSanitize = false;
        foreach (char ch in nfc)
        {
            if (ch < 0x20 || ch == 0x7F)
            {
                needsSanitize = true;
                break;
            }
        }

        if (!needsSanitize)
        {
            return nfc;
        }

        var sb = new StringBuilder(nfc.Length);
        for (int i = 0; i < nfc.Length; i++)
        {
            char ch = nfc[i];
            if (ch == '\r' && i + 1 < nfc.Length && nfc[i + 1] == '\n')
            {
                i++;
                sb.Append(' ');
                continue;
            }

            if (ch is '\r' or '\n' or '\t')
            {
                sb.Append(' ');
                continue;
            }

            if (ch < 0x20 || ch == 0x7F)
            {
                continue;
            }

            sb.Append(ch);
        }

        return sb.ToString();
    }

    private static byte[] ReadAllStreamBytes(Stream stream)
    {
        using var ms = new MemoryStream();
        stream.CopyTo(ms);
        return ms.ToArray();
    }

    private static void ValidateFontSize(double fontSize)
    {
        if (!double.IsFinite(fontSize) || fontSize <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(fontSize), fontSize, "Font size must be finite and greater than zero.");
        }
    }
}
