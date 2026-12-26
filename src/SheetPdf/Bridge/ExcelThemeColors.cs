using System.Globalization;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Bridge;

/// <summary>
/// Resolves OpenXML SpreadsheetML colors across all three OOXML color modes:
/// direct <c>rgb</c>, <c>theme</c> + HSL <c>tint</c> (from <c>xl/theme/theme1.xml</c>),
/// and the 64-color legacy <c>indexed</c> palette (plus custom <c>indexedColors</c> overrides).
/// </summary>
internal sealed class ExcelThemeColors
{
    private static readonly XNamespace DrawingMainNs = OpenXmlNamespaces.DrawingMain;
    private static readonly XNamespace StrictDrawingMainNs = "http://purl.oclc.org/ooxml/drawingml/main";

    // SpreadsheetML theme index order (ISO/IEC 29500-1 §18.8.19):
    // 0: lt1, 1: dk1, 2: lt2, 3: dk2, 4..9: accent1..accent6, 10: hlink, 11: folHlink.
    private static readonly string[] ThemeSlotElementNames =
    [
        "lt1",
        "dk1",
        "lt2",
        "dk2",
        "accent1",
        "accent2",
        "accent3",
        "accent4",
        "accent5",
        "accent6",
        "hlink",
        "folHlink"
    ];

    // Standard Microsoft Office 2013+ default theme colors.
    private static readonly PdfColor[] DefaultOfficeThemePalette =
    [
        new(0xFF, 0xFF, 0xFF), // 0: lt1 (window)
        new(0x00, 0x00, 0x00), // 1: dk1 (windowText)
        new(0xE7, 0xE6, 0xE6), // 2: lt2
        new(0x44, 0x54, 0x6A), // 3: dk2
        new(0x44, 0x72, 0xC4), // 4: accent1
        new(0xED, 0x7D, 0x31), // 5: accent2
        new(0xA5, 0xA5, 0xA5), // 6: accent3
        new(0xFF, 0xC0, 0x00), // 7: accent4
        new(0x5B, 0x9B, 0xD5), // 8: accent5
        new(0x70, 0xAD, 0x47), // 9: accent6
        new(0x05, 0x63, 0xC1), // 10: hlink
        new(0x95, 0x4F, 0x72)  // 11: folHlink
    ];

    // ECMA-376 §18.8.27 legacy 64-color indexed palette (indexes 0..63).
    private static readonly PdfColor[] DefaultIndexedPalette =
    [
        new(0x00, 0x00, 0x00), // 0
        new(0xFF, 0xFF, 0xFF), // 1
        new(0xFF, 0x00, 0x00), // 2
        new(0x00, 0xFF, 0x00), // 3
        new(0x00, 0x00, 0xFF), // 4
        new(0xFF, 0xFF, 0x00), // 5
        new(0xFF, 0x00, 0xFF), // 6
        new(0x00, 0xFF, 0xFF), // 7
        new(0x00, 0x00, 0x00), // 8
        new(0xFF, 0xFF, 0xFF), // 9
        new(0xFF, 0x00, 0x00), // 10
        new(0x00, 0xFF, 0x00), // 11
        new(0x00, 0x00, 0xFF), // 12
        new(0xFF, 0xFF, 0x00), // 13
        new(0xFF, 0x00, 0xFF), // 14
        new(0x00, 0xFF, 0xFF), // 15
        new(0x80, 0x00, 0x00), // 16
        new(0x00, 0x80, 0x00), // 17
        new(0x00, 0x00, 0x80), // 18
        new(0x80, 0x80, 0x00), // 19
        new(0x80, 0x00, 0x80), // 20
        new(0x00, 0x80, 0x80), // 21
        new(0xC0, 0xC0, 0xC0), // 22
        new(0x80, 0x80, 0x80), // 23
        new(0x99, 0x99, 0xFF), // 24
        new(0x99, 0x33, 0x66), // 25
        new(0xFF, 0xFF, 0xCC), // 26
        new(0xCC, 0xFF, 0xFF), // 27
        new(0x66, 0x00, 0x66), // 28
        new(0xFF, 0x80, 0x80), // 29
        new(0x00, 0x66, 0xCC), // 30
        new(0xCC, 0xCC, 0xFF), // 31
        new(0x00, 0x00, 0x80), // 32
        new(0xFF, 0x00, 0xFF), // 33
        new(0xFF, 0xFF, 0x00), // 34
        new(0x00, 0xFF, 0xFF), // 35
        new(0x80, 0x00, 0x80), // 36
        new(0x80, 0x00, 0x00), // 37
        new(0x00, 0x80, 0x80), // 38
        new(0x00, 0x00, 0xFF), // 39
        new(0x00, 0xCC, 0xFF), // 40
        new(0xCC, 0xFF, 0xFF), // 41
        new(0xCC, 0xFF, 0xCC), // 42
        new(0xFF, 0xFF, 0x99), // 43
        new(0x99, 0xCC, 0xFF), // 44
        new(0xFF, 0x99, 0xCC), // 45
        new(0xCC, 0x99, 0xFF), // 46
        new(0xFF, 0xCC, 0x99), // 47
        new(0x33, 0x66, 0xFF), // 48
        new(0x33, 0xCC, 0xCC), // 49
        new(0x99, 0xCC, 0x00), // 50
        new(0xFF, 0xCC, 0x00), // 51
        new(0xFF, 0x99, 0x00), // 52
        new(0xFF, 0x66, 0x00), // 53
        new(0x66, 0x66, 0x99), // 54
        new(0x96, 0x96, 0x96), // 55
        new(0x00, 0x33, 0x66), // 56
        new(0x33, 0x99, 0x66), // 57
        new(0x00, 0x33, 0x00), // 58
        new(0x33, 0x33, 0x00), // 59
        new(0x99, 0x33, 0x00), // 60
        new(0x99, 0x33, 0x66), // 61
        new(0x33, 0x33, 0x99), // 62
        new(0x33, 0x33, 0x33)  // 63
    ];

    private readonly PdfColor[] _themePalette;

    private ExcelThemeColors(PdfColor[] themePalette)
    {
        _themePalette = themePalette;
    }

    public static ExcelThemeColors Default { get; } = new((PdfColor[])DefaultOfficeThemePalette.Clone());

    public static ExcelThemeColors Load(XlsxPackage package, string? themePartPath = null)
    {
        ArgumentNullException.ThrowIfNull(package);

        string resolvedPath = string.IsNullOrWhiteSpace(themePartPath)
            ? "xl/theme/theme1.xml"
            : themePartPath;

        XDocument? doc = package.LoadPartXml(resolvedPath);
        if (doc?.Root is null)
        {
            return Default;
        }

        XNamespace aNs = doc.Root.Name.Namespace == StrictDrawingMainNs
            ? StrictDrawingMainNs
            : DrawingMainNs;

        XElement? clrScheme = doc.Root.Element(aNs + "themeElements")?.Element(aNs + "clrScheme");
        if (clrScheme is null)
        {
            return Default;
        }

        PdfColor[] palette = (PdfColor[])DefaultOfficeThemePalette.Clone();
        for (int i = 0; i < ThemeSlotElementNames.Length; i++)
        {
            XElement? slotEl = clrScheme.Element(aNs + ThemeSlotElementNames[i]);
            if (slotEl is not null && TryParseDrawingColorElement(slotEl, aNs, out PdfColor parsed))
            {
                palette[i] = parsed;
            }
        }

        return new ExcelThemeColors(palette);
    }

    public PdfColor GetThemeColor(int themeIndex) =>
        themeIndex >= 0 && themeIndex < _themePalette.Length
            ? _themePalette[themeIndex]
            : PdfColor.Black;

    public static PdfColor? GetIndexedColor(
        int indexed,
        IReadOnlyList<PdfColor>? customIndexedPalette = null,
        PdfColor? systemForegroundColor = null,
        PdfColor? systemBackgroundColor = null)
    {
        if (indexed == 64)
        {
            return systemForegroundColor ?? PdfColor.Black;
        }

        if (indexed == 65)
        {
            return systemBackgroundColor ?? PdfColor.White;
        }

        if (indexed == 81)
        {
            return new PdfColor(0xFF, 0xFF, 0xE1);
        }

        if (customIndexedPalette is not null && indexed >= 0 && indexed < customIndexedPalette.Count)
        {
            return customIndexedPalette[indexed];
        }

        if (indexed >= 0 && indexed < DefaultIndexedPalette.Length)
        {
            return DefaultIndexedPalette[indexed];
        }

        return null;
    }

    public PdfColor? ResolveColor(
        XElement? colorElement,
        PdfColor? autoColor,
        IReadOnlyList<PdfColor>? customIndexedPalette = null,
        PdfColor? systemForegroundColor = null,
        PdfColor? systemBackgroundColor = null)
    {
        if (colorElement is null)
        {
            return null;
        }

        PdfColor? baseColor = null;

        string? rgbAttr = colorElement.Attribute("rgb")?.Value;
        string? themeAttr = colorElement.Attribute("theme")?.Value;
        string? indexedAttr = colorElement.Attribute("indexed")?.Value;
        string? autoAttr = colorElement.Attribute("auto")?.Value;

        if (!string.IsNullOrWhiteSpace(rgbAttr) && PdfColor.TryParseHex(rgbAttr, out PdfColor rgbColor))
        {
            baseColor = rgbColor;
        }
        else if (!string.IsNullOrWhiteSpace(themeAttr) &&
                 int.TryParse(themeAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int themeIdx) &&
                 themeIdx >= 0 && themeIdx < _themePalette.Length)
        {
            baseColor = _themePalette[themeIdx];
        }
        else if (!string.IsNullOrWhiteSpace(indexedAttr) &&
                 int.TryParse(indexedAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int indexedIdx))
        {
            baseColor = GetIndexedColor(indexedIdx, customIndexedPalette, systemForegroundColor, systemBackgroundColor);
        }
        else if (string.Equals(autoAttr, "1", StringComparison.Ordinal) ||
                 string.Equals(autoAttr, "true", StringComparison.OrdinalIgnoreCase))
        {
            baseColor = autoColor;
        }

        if (baseColor is null)
        {
            return null;
        }

        string? tintAttr = colorElement.Attribute("tint")?.Value;
        if (!string.IsNullOrWhiteSpace(tintAttr) &&
            double.TryParse(tintAttr, NumberStyles.Float, CultureInfo.InvariantCulture, out double tint) &&
            double.IsFinite(tint) &&
            Math.Abs(tint) > 1e-9)
        {
            return ApplyTint(baseColor.Value, tint);
        }

        return baseColor.Value;
    }

    /// <summary>
    /// Applies the ISO/IEC 29500-1 §18.8.19 HSL luminance tint transformation.
    /// Negative <paramref name="tint"/> darkens toward black; positive <paramref name="tint"/> lightens toward white.
    /// </summary>
    public static PdfColor ApplyTint(PdfColor color, double tint)
    {
        if (!double.IsFinite(tint) || Math.Abs(tint) < 1e-9)
        {
            return color;
        }

        double clampedTint = Math.Clamp(tint, -1.0, 1.0);
        RgbToHsl(color, out double h, out double s, out double l);

        double adjustedL = clampedTint < 0.0
            ? l * (1.0 + clampedTint)
            : (l * (1.0 - clampedTint)) + clampedTint;

        adjustedL = Math.Clamp(adjustedL, 0.0, 1.0);
        return HslToRgb(h, s, adjustedL);
    }

    private static bool TryParseDrawingColorElement(XElement slotElement, XNamespace aNs, out PdfColor color)
    {
        XElement? srgb = slotElement.Element(aNs + "srgbClr");
        if (srgb is not null && PdfColor.TryParseHex(srgb.Attribute("val")?.Value, out color))
        {
            return true;
        }

        XElement? sysClr = slotElement.Element(aNs + "sysClr");
        if (sysClr is not null)
        {
            if (PdfColor.TryParseHex(sysClr.Attribute("lastClr")?.Value, out color))
            {
                return true;
            }

            string? sysVal = sysClr.Attribute("val")?.Value;
            if (string.Equals(sysVal, "windowText", StringComparison.OrdinalIgnoreCase))
            {
                color = PdfColor.Black;
                return true;
            }

            if (string.Equals(sysVal, "window", StringComparison.OrdinalIgnoreCase))
            {
                color = PdfColor.White;
                return true;
            }
        }

        color = default;
        return false;
    }

    private static void RgbToHsl(PdfColor color, out double h, out double s, out double l)
    {
        double r = color.R / 255.0;
        double g = color.G / 255.0;
        double b = color.B / 255.0;

        double max = Math.Max(r, Math.Max(g, b));
        double min = Math.Min(r, Math.Min(g, b));
        l = (max + min) / 2.0;

        double delta = max - min;
        if (delta < 1e-12)
        {
            h = 0.0;
            s = 0.0;
            return;
        }

        s = l > 0.5
            ? delta / (2.0 - max - min)
            : delta / (max + min);

        if (max == r)
        {
            h = ((g - b) / delta) + (g < b ? 6.0 : 0.0);
        }
        else if (max == g)
        {
            h = ((b - r) / delta) + 2.0;
        }
        else
        {
            h = ((r - g) / delta) + 4.0;
        }

        h /= 6.0;
    }

    private static PdfColor HslToRgb(double h, double s, double l)
    {
        double r;
        double g;
        double b;

        if (s < 1e-12)
        {
            r = l;
            g = l;
            b = l;
        }
        else
        {
            double q = l < 0.5 ? l * (1.0 + s) : (l + s) - (l * s);
            double p = (2.0 * l) - q;
            r = HueToChannel(p, q, h + (1.0 / 3.0));
            g = HueToChannel(p, q, h);
            b = HueToChannel(p, q, h - (1.0 / 3.0));
        }

        byte rb = (byte)Math.Clamp((int)Math.Round(r * 255.0, MidpointRounding.AwayFromZero), 0, 255);
        byte gb = (byte)Math.Clamp((int)Math.Round(g * 255.0, MidpointRounding.AwayFromZero), 0, 255);
        byte bb = (byte)Math.Clamp((int)Math.Round(b * 255.0, MidpointRounding.AwayFromZero), 0, 255);
        return new PdfColor(rb, gb, bb);
    }

    private static double HueToChannel(double p, double q, double t)
    {
        if (t < 0.0)
        {
            t += 1.0;
        }

        if (t > 1.0)
        {
            t -= 1.0;
        }

        if (t < 1.0 / 6.0)
        {
            return p + ((q - p) * 6.0 * t);
        }

        if (t < 0.5)
        {
            return q;
        }

        if (t < 2.0 / 3.0)
        {
            return p + ((q - p) * ((2.0 / 3.0) - t) * 6.0);
        }

        return p;
    }
}
