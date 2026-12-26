using System.Globalization;

namespace SheetPdf;

/// <summary>
/// Standard physical paper sizes supported by SheetPdf.
/// </summary>
public enum PaperSize
{
    /// <summary>
    /// ISO A4 (210 × 297 mm, 595.28 × 841.89 pt).
    /// </summary>
    A4,

    /// <summary>
    /// US Letter (8.5 × 11 in, 612 × 792 pt).
    /// </summary>
    Letter,

    /// <summary>
    /// US Legal (8.5 × 14 in, 612 × 1008 pt).
    /// </summary>
    Legal,

    /// <summary>
    /// ISO A3 (297 × 420 mm, 841.89 × 1190.55 pt).
    /// </summary>
    A3,

    /// <summary>
    /// ISO A5 (148 × 210 mm, 419.53 × 595.28 pt).
    /// </summary>
    A5
}

/// <summary>
/// Page orientation for PDF pages.
/// </summary>
public enum PageOrientation
{
    /// <summary>
    /// Vertical page orientation (height greater than width).
    /// </summary>
    Portrait,

    /// <summary>
    /// Horizontal page orientation (width greater than height).
    /// </summary>
    Landscape
}

/// <summary>
/// Stroke pattern styles for PDF vector lines and rectangle borders.
/// </summary>
public enum PdfLineStyle
{
    /// <summary>
    /// Continuous solid stroke.
    /// </summary>
    Solid,

    /// <summary>
    /// Repeating dashed stroke.
    /// </summary>
    Dashed,

    /// <summary>
    /// Repeating dotted stroke.
    /// </summary>
    Dotted,

    /// <summary>
    /// Alternating dash and dot stroke.
    /// </summary>
    DashDot
}

/// <summary>
/// Horizontal text alignment within a bounding width.
/// </summary>
public enum PdfTextAlignment
{
    /// <summary>
    /// Aligns text to the left edge.
    /// </summary>
    Left,

    /// <summary>
    /// Centers text horizontally within the available width.
    /// </summary>
    Center,

    /// <summary>
    /// Aligns text to the right edge.
    /// </summary>
    Right
}

/// <summary>
/// Built-in PDF Standard 14 Type 1 fonts (WinAnsi / ASCII encoding, zero embedded font overhead).
/// For full Unicode scripts (Vietnamese, Chinese, etc.), TrueType fonts are supported in Step 2.2+.
/// </summary>
public enum PdfStandardFont
{
    /// <summary>
    /// Helvetica regular sans-serif font.
    /// </summary>
    Helvetica,

    /// <summary>
    /// Helvetica bold sans-serif font.
    /// </summary>
    HelveticaBold,

    /// <summary>
    /// Helvetica oblique (italic) sans-serif font.
    /// </summary>
    HelveticaOblique,

    /// <summary>
    /// Helvetica bold oblique sans-serif font.
    /// </summary>
    HelveticaBoldOblique,

    /// <summary>
    /// Courier regular monospace font.
    /// </summary>
    Courier,

    /// <summary>
    /// Courier bold monospace font.
    /// </summary>
    CourierBold,

    /// <summary>
    /// Times-Roman regular serif font.
    /// </summary>
    TimesRoman,

    /// <summary>
    /// Times-Bold serif font.
    /// </summary>
    TimesBold
}

/// <summary>
/// Represents a PDF page or box dimension in points (1 pt = 1/72 inch).
/// </summary>
public readonly record struct PdfSize
{
    private const double PointsPerInch = 72.0;
    private const double MillimetersPerInch = 25.4;

    /// <summary>
    /// Initializes a new <see cref="PdfSize"/> with the specified width and height in PDF points.
    /// </summary>
    /// <param name="width">The width in PDF points. Must be finite and greater than zero.</param>
    /// <param name="height">The height in PDF points. Must be finite and greater than zero.</param>
    public PdfSize(double width, double height)
    {
        if (!double.IsFinite(width) || width <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(width), width, "Width must be a finite number greater than zero.");
        }

        if (!double.IsFinite(height) || height <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(height), height, "Height must be a finite number greater than zero.");
        }

        Width = width;
        Height = height;
    }

    /// <summary>
    /// Gets the width in PDF points.
    /// </summary>
    public double Width { get; }

    /// <summary>
    /// Gets the height in PDF points.
    /// </summary>
    public double Height { get; }

    /// <summary>
    /// ISO A4 Portrait size (595.28 × 841.89 pt).
    /// </summary>
    public static PdfSize A4Portrait => new(595.28, 841.89);

    /// <summary>
    /// ISO A4 Landscape size (841.89 × 595.28 pt).
    /// </summary>
    public static PdfSize A4Landscape => new(841.89, 595.28);

    /// <summary>
    /// US Letter Portrait size (612 × 792 pt).
    /// </summary>
    public static PdfSize LetterPortrait => new(612.0, 792.0);

    /// <summary>
    /// US Letter Landscape size (792 × 612 pt).
    /// </summary>
    public static PdfSize LetterLandscape => new(792.0, 612.0);

    /// <summary>
    /// Creates a <see cref="PdfSize"/> from a standard <see cref="PaperSize"/> and <see cref="PageOrientation"/>.
    /// </summary>
    /// <param name="paperSize">The standard paper size.</param>
    /// <param name="orientation">The page orientation.</param>
    /// <returns>The resolved page dimensions in points.</returns>
    public static PdfSize FromPaperSize(PaperSize paperSize, PageOrientation orientation = PageOrientation.Portrait)
    {
        PdfSize portrait = paperSize switch
        {
            PaperSize.A4 => new PdfSize(595.28, 841.89),
            PaperSize.Letter => new PdfSize(612.0, 792.0),
            PaperSize.Legal => new PdfSize(612.0, 1008.0),
            PaperSize.A3 => new PdfSize(841.89, 1190.55),
            PaperSize.A5 => new PdfSize(419.53, 595.28),
            _ => throw new ArgumentOutOfRangeException(nameof(paperSize), paperSize, "Unsupported paper size.")
        };

        return orientation switch
        {
            PageOrientation.Portrait => portrait,
            PageOrientation.Landscape => new PdfSize(portrait.Height, portrait.Width),
            _ => throw new ArgumentOutOfRangeException(nameof(orientation), orientation, "Unsupported page orientation.")
        };
    }

    /// <summary>
    /// Creates a <see cref="PdfSize"/> from millimeter dimensions.
    /// </summary>
    /// <param name="widthMm">The width in millimeters.</param>
    /// <param name="heightMm">The height in millimeters.</param>
    /// <returns>The size converted to PDF points.</returns>
    public static PdfSize FromMillimeters(double widthMm, double heightMm)
        => new(widthMm * PointsPerInch / MillimetersPerInch, heightMm * PointsPerInch / MillimetersPerInch);

    /// <summary>
    /// Creates a <see cref="PdfSize"/> from inch dimensions.
    /// </summary>
    /// <param name="widthInches">The width in inches.</param>
    /// <param name="heightInches">The height in inches.</param>
    /// <returns>The size converted to PDF points.</returns>
    public static PdfSize FromInches(double widthInches, double heightInches)
        => new(widthInches * PointsPerInch, heightInches * PointsPerInch);
}

/// <summary>
/// Represents an opaque 24-bit sRGB color for PDF fill and stroke operations.
/// </summary>
/// <param name="R">Red channel (0–255).</param>
/// <param name="G">Green channel (0–255).</param>
/// <param name="B">Blue channel (0–255).</param>
public readonly record struct PdfColor(byte R, byte G, byte B)
{
    /// <summary>Pure black (<c>#000000</c>).</summary>
    public static PdfColor Black => new(0, 0, 0);

    /// <summary>Pure white (<c>#FFFFFF</c>).</summary>
    public static PdfColor White => new(255, 255, 255);

    /// <summary>Dark neutral gray (<c>#333333</c>).</summary>
    public static PdfColor DarkGray => new(51, 51, 51);

    /// <summary>Medium gray (<c>#808080</c>).</summary>
    public static PdfColor Gray => new(128, 128, 128);

    /// <summary>Light neutral border/fill gray (<c>#D9D9D9</c>).</summary>
    public static PdfColor LightGray => new(217, 217, 217);

    /// <summary>Corporate navy blue (<c>#1F4E78</c>).</summary>
    public static PdfColor Navy => new(31, 78, 120);

    /// <summary>Standard accent blue (<c>#2F75B5</c>).</summary>
    public static PdfColor Blue => new(47, 117, 181);

    /// <summary>Standard alert red (<c>#C00000</c>).</summary>
    public static PdfColor Red => new(192, 0, 0);

    /// <summary>Standard success green (<c>#2E7D32</c>).</summary>
    public static PdfColor Green => new(46, 125, 50);

    /// <summary>
    /// Creates a <see cref="PdfColor"/> from individual 8-bit RGB channels.
    /// </summary>
    public static PdfColor FromRgb(byte r, byte g, byte b) => new(r, g, b);

    /// <summary>
    /// Parses a hexadecimal color string in <c>#RGB</c>, <c>#RRGGBB</c>, or <c>#AARRGGBB</c> form
    /// (leading <c>#</c> is optional; alpha prefix in 8-digit ARGB strings is ignored).
    /// </summary>
    /// <param name="hex">The hexadecimal color string.</param>
    /// <returns>The parsed <see cref="PdfColor"/>.</returns>
    public static PdfColor FromHex(string hex)
    {
        if (!TryParseHex(hex, out PdfColor color))
        {
            throw new FormatException($"Invalid hexadecimal color string '{hex}'. Expected #RGB, #RRGGBB, or #AARRGGBB.");
        }

        return color;
    }

    /// <summary>
    /// Attempts to parse a hexadecimal color string in <c>#RGB</c>, <c>#RRGGBB</c>, or <c>#AARRGGBB</c> form.
    /// </summary>
    /// <param name="hex">The hexadecimal color string.</param>
    /// <param name="color">The parsed color when parsing succeeds.</param>
    /// <returns><see langword="true"/> if parsing succeeded; otherwise <see langword="false"/>.</returns>
    public static bool TryParseHex(string? hex, out PdfColor color)
    {
        color = default;
        if (string.IsNullOrWhiteSpace(hex))
        {
            return false;
        }

        ReadOnlySpan<char> span = hex.AsSpan().Trim();
        if (span.Length > 0 && span[0] == '#')
        {
            span = span[1..];
        }

        if (span.Length == 3)
        {
            if (byte.TryParse(span.Slice(0, 1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte r4)
                && byte.TryParse(span.Slice(1, 1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte g4)
                && byte.TryParse(span.Slice(2, 1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte b4))
            {
                color = new PdfColor((byte)(r4 * 17), (byte)(g4 * 17), (byte)(b4 * 17));
                return true;
            }

            return false;
        }

        if (span.Length == 8)
        {
            // OpenXML uses AARRGGBB; ignore AA for opaque RGB PDF color.
            if (!byte.TryParse(span.Slice(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _))
            {
                return false;
            }

            span = span[2..];
        }

        if (span.Length == 6
            && byte.TryParse(span.Slice(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte r)
            && byte.TryParse(span.Slice(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte g)
            && byte.TryParse(span.Slice(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte b))
        {
            color = new PdfColor(r, g, b);
            return true;
        }

        return false;
    }

    /// <summary>
    /// Returns the color in uppercase <c>#RRGGBB</c> hexadecimal form.
    /// </summary>
    public string ToHex() => string.Create(CultureInfo.InvariantCulture, $"#{R:X2}{G:X2}{B:X2}");
}

/// <summary>
/// Document information dictionary (<c>/Info</c>) metadata embedded in a generated PDF.
/// </summary>
public sealed class PdfMetadata
{
    /// <summary>
    /// Gets or sets the document title.
    /// </summary>
    public string? Title { get; set; }

    /// <summary>
    /// Gets or sets the document author.
    /// </summary>
    public string? Author { get; set; }

    /// <summary>
    /// Gets or sets the document subject.
    /// </summary>
    public string? Subject { get; set; }

    /// <summary>
    /// Gets or sets comma- or space-separated document keywords.
    /// </summary>
    public string? Keywords { get; set; }

    /// <summary>
    /// Gets or sets the creating application name. Defaults to <c>SheetPdf</c>.
    /// </summary>
    public string? Creator { get; set; } = "SheetPdf";

    /// <summary>
    /// Gets or sets the PDF producer name. Defaults to <c>SheetPdf</c>.
    /// </summary>
    public string? Producer { get; set; } = "SheetPdf";

    /// <summary>
    /// Gets or sets an optional document creation timestamp.
    /// Leave <see langword="null"/> for deterministic output across runs.
    /// </summary>
    public DateTimeOffset? CreationDate { get; set; }
}
