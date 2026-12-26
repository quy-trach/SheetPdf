using System.Globalization;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Bridge;

/// <summary>
/// Full OpenXML <c>xl/styles.xml</c> resolver for Excel-to-PDF rendering.
/// Resolves fonts, solid/pattern fills, 4-edge borders, alignments, number formats,
/// and <c>cellStyleXfs</c> inheritance using workbook theme and indexed colors.
/// </summary>
internal sealed class ExcelStyleSheet
{
    private static readonly Dictionary<int, string> BuiltInNumberFormats = new()
    {
        [0] = "General",
        [1] = "0",
        [2] = "0.00",
        [3] = "#,##0",
        [4] = "#,##0.00",
        [5] = "$#,##0;($#,##0)",
        [6] = "$#,##0;[Red]($#,##0)",
        [7] = "$#,##0.00;($#,##0.00)",
        [8] = "$#,##0.00;[Red]($#,##0.00)",
        [9] = "0%",
        [10] = "0.00%",
        [11] = "0.00E+00",
        [12] = "# ?/?",
        [13] = "# ??/??",
        [14] = "yyyy-mm-dd",
        [15] = "d-mmm-yy",
        [16] = "d-mmm",
        [17] = "mmm-yy",
        [18] = "h:mm AM/PM",
        [19] = "h:mm:ss AM/PM",
        [20] = "h:mm",
        [21] = "h:mm:ss",
        [22] = "yyyy-mm-dd h:mm",
        [27] = "yyyy/mm/dd",
        [28] = "yyyy/mm/dd",
        [29] = "yyyy/mm/dd",
        [30] = "m/d/yy",
        [31] = "yyyy\"年\"m\"月\"d\"日\"",
        [32] = "h\"時\"mm\"分\"",
        [33] = "h\"時\"mm\"分\"ss\"秒\"",
        [34] = "yyyy\"年\"m\"月\"",
        [35] = "m\"月\"d\"日\"",
        [36] = "yyyy/mm/dd",
        [37] = "#,##0;(#,##0)",
        [38] = "#,##0;[Red](#,##0)",
        [39] = "#,##0.00;(#,##0.00)",
        [40] = "#,##0.00;[Red](#,##0.00)",
        [41] = "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)",
        [42] = "_($* #,##0_);_($* (#,##0);_($* \"-\"_);_(@_)",
        [43] = "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)",
        [44] = "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)",
        [45] = "mm:ss",
        [46] = "[h]:mm:ss",
        [47] = "mm:ss.0",
        [48] = "##0.0E+0",
        [49] = "@",
        [50] = "yyyy/mm/dd",
        [51] = "yyyy/mm/dd",
        [52] = "yyyy\"年\"m\"月\"",
        [53] = "m\"月\"d\"日\"",
        [54] = "yyyy/mm/dd",
        [55] = "yyyy\"年\"m\"月\"",
        [56] = "m\"月\"d\"日\"",
        [57] = "yyyy/mm/dd",
        [58] = "m\"月\"d\"日\""
    };

    private readonly List<ExcelCellStyle> _cellStyles;
    private readonly List<ExcelFontStyle> _fonts;

    private ExcelStyleSheet(
        ExcelThemeColors themeColors,
        List<ExcelFontStyle> fonts,
        List<ExcelCellStyle> cellStyles)
    {
        ThemeColors = themeColors;
        _fonts = fonts;
        _cellStyles = cellStyles;
    }

    public ExcelThemeColors ThemeColors { get; }

    public int StyleCount => _cellStyles.Count;

    public ExcelFontStyle DefaultFont => _fonts.Count > 0 ? _fonts[0] : ExcelFontStyle.Default;

    public ExcelCellStyle DefaultStyle => _cellStyles.Count > 0 ? _cellStyles[0] : ExcelCellStyle.Default;

    public static ExcelStyleSheet Load(WorkbookStructure workbook)
    {
        ArgumentNullException.ThrowIfNull(workbook);

        string workbookRelsPath = XlsxPackage.GetRelsPathForPart(workbook.WorkbookPartPath);
        Dictionary<string, (string Type, string TargetPartPath)> relMap =
            WorkbookStructure.LoadRelationships(workbook.Package, workbookRelsPath);

        string workbookDir = GetParentFolderPrefix(workbook.WorkbookPartPath);
        string stylesPath = string.Concat(workbookDir, "styles.xml");
        string themePath = string.Concat(workbookDir, "theme/theme1.xml");

        foreach ((string type, string targetPartPath) in relMap.Values)
        {
            if (OpenXmlNamespaces.IsOfficeRelationshipType(type, "styles"))
            {
                stylesPath = targetPartPath;
            }
            else if (OpenXmlNamespaces.IsOfficeRelationshipType(type, "theme"))
            {
                themePath = targetPartPath;
            }
        }

        return Load(workbook.Package, stylesPath, themePath);
    }

    public static ExcelStyleSheet Load(
        XlsxPackage package,
        string stylesPartPath = StyleSheetInfo.DefaultPartPath,
        string? themePartPath = null)
    {
        ArgumentNullException.ThrowIfNull(package);

        ExcelThemeColors themeColors = ExcelThemeColors.Load(package, themePartPath);
        XDocument? doc = package.LoadPartXml(stylesPartPath);
        if (doc?.Root is null)
        {
            return new ExcelStyleSheet(themeColors, [ExcelFontStyle.Default], [ExcelCellStyle.Default]);
        }

        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root);
        List<PdfColor>? customIndexedPalette = ParseCustomIndexedColors(doc.Root, ns);
        Dictionary<int, string> customNumberFormats = ParseCustomNumberFormats(doc.Root, ns);
        List<ExcelFontStyle> fonts = ParseFonts(doc.Root, ns, themeColors, customIndexedPalette);
        List<PdfColor?> fills = ParseFills(doc.Root, ns, themeColors, customIndexedPalette);
        List<ExcelBorder> borders = ParseBorders(doc.Root, ns, themeColors, customIndexedPalette);
        List<RawXf> cellStyleXfs = ParseXfList(doc.Root.Element(ns + "cellStyleXfs"), ns);
        List<RawXf> cellXfs = ParseXfList(doc.Root.Element(ns + "cellXfs"), ns);

        List<ExcelCellStyle> resolvedStyles = new(Math.Max(1, cellXfs.Count));
        for (int i = 0; i < cellXfs.Count; i++)
        {
            RawXf xf = cellXfs[i];
            RawXf? baseXf = xf.XfId is >= 0 && xf.XfId.Value < cellStyleXfs.Count
                ? cellStyleXfs[xf.XfId.Value]
                : null;

            int numFmtId = ResolveInheritedIndex(xf.NumFmtId, xf.ApplyNumberFormat, baseXf?.NumFmtId ?? 0);
            int fontId = ResolveInheritedIndex(xf.FontId, xf.ApplyFont, baseXf?.FontId ?? 0);
            int fillId = ResolveInheritedIndex(xf.FillId, xf.ApplyFill, baseXf?.FillId ?? 0);
            int borderId = ResolveInheritedIndex(xf.BorderId, xf.ApplyBorder, baseXf?.BorderId ?? 0);

            string formatCode = ResolveNumberFormatCode(numFmtId, customNumberFormats);
            bool isDate = StyleSheetInfo.IsBuiltInDateFormatId(numFmtId) ||
                          (customNumberFormats.TryGetValue(numFmtId, out string? customCode) &&
                           StyleSheetInfo.IsDateFormatCode(customCode));
            bool isText = numFmtId == 49 || string.Equals(formatCode.Trim(), "@", StringComparison.Ordinal);

            ExcelFontStyle font = fontId >= 0 && fontId < fonts.Count ? fonts[fontId] : ExcelFontStyle.Default;
            PdfColor? fill = fillId >= 0 && fillId < fills.Count ? fills[fillId] : null;
            ExcelBorder border = borderId >= 0 && borderId < borders.Count ? borders[borderId] : ExcelBorder.None;
            ExcelAlignment alignment = ResolveAlignment(xf, baseXf);

            resolvedStyles.Add(new ExcelCellStyle(
                StyleIndex: i,
                NumberFormatId: numFmtId,
                NumberFormatCode: formatCode,
                IsDateFormat: isDate,
                IsTextFormat: isText,
                Font: font,
                FillColor: fill,
                Border: border,
                Alignment: alignment));
        }

        if (resolvedStyles.Count == 0)
        {
            resolvedStyles.Add(ExcelCellStyle.Default);
        }

        return new ExcelStyleSheet(themeColors, fonts, resolvedStyles);
    }

    public ExcelCellStyle GetStyle(int styleIndex) =>
        styleIndex >= 0 && styleIndex < _cellStyles.Count
            ? _cellStyles[styleIndex]
            : DefaultStyle;

    public static string GetBuiltInNumberFormatCode(int numFmtId) =>
        BuiltInNumberFormats.TryGetValue(numFmtId, out string? code) ? code : "General";

    private static string ResolveNumberFormatCode(int numFmtId, Dictionary<int, string> customFormats)
    {
        if (customFormats.TryGetValue(numFmtId, out string? custom))
        {
            return custom;
        }

        return GetBuiltInNumberFormatCode(numFmtId);
    }

    private static List<PdfColor>? ParseCustomIndexedColors(XElement root, XNamespace ns)
    {
        XElement? indexedColorsEl = root.Element(ns + "colors")?.Element(ns + "indexedColors");
        if (indexedColorsEl is null)
        {
            return null;
        }

        List<PdfColor> palette = [];
        foreach (XElement rgbColorEl in indexedColorsEl.Elements(ns + "rgbColor"))
        {
            string? rgb = rgbColorEl.Attribute("rgb")?.Value;
            palette.Add(PdfColor.TryParseHex(rgb, out PdfColor parsed) ? parsed : PdfColor.Black);
        }

        return palette.Count > 0 ? palette : null;
    }

    private static Dictionary<int, string> ParseCustomNumberFormats(XElement root, XNamespace ns)
    {
        Dictionary<int, string> formats = [];
        XElement? numFmtsEl = root.Element(ns + "numFmts");
        if (numFmtsEl is null)
        {
            return formats;
        }

        foreach (XElement fmtEl in numFmtsEl.Elements(ns + "numFmt"))
        {
            string? idText = fmtEl.Attribute("numFmtId")?.Value;
            string? code = fmtEl.Attribute("formatCode")?.Value;
            if (int.TryParse(idText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) &&
                code is not null)
            {
                formats[id] = code;
            }
        }

        return formats;
    }

    private static List<ExcelFontStyle> ParseFonts(
        XElement root,
        XNamespace ns,
        ExcelThemeColors themeColors,
        IReadOnlyList<PdfColor>? customIndexedPalette)
    {
        List<ExcelFontStyle> fonts = [];
        XElement? fontsEl = root.Element(ns + "fonts");
        if (fontsEl is null)
        {
            fonts.Add(ExcelFontStyle.Default);
            return fonts;
        }

        foreach (XElement fontEl in fontsEl.Elements(ns + "font"))
        {
            string name = fontEl.Element(ns + "name")?.Attribute("val")?.Value
                ?? fontEl.Element(ns + "rFont")?.Attribute("val")?.Value
                ?? ExcelFontStyle.Default.Name;

            double size = ExcelFontStyle.Default.SizePoints;
            string? szText = fontEl.Element(ns + "sz")?.Attribute("val")?.Value;
            if (double.TryParse(szText, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsedSize) &&
                double.IsFinite(parsedSize) &&
                parsedSize > 0.0)
            {
                size = parsedSize;
            }

            bool bold = ParseToggleElement(fontEl.Element(ns + "b"));
            bool italic = ParseToggleElement(fontEl.Element(ns + "i"));
            bool strikethrough = ParseToggleElement(fontEl.Element(ns + "strike"));

            XElement? uEl = fontEl.Element(ns + "u");
            bool underline = uEl is not null &&
                             !string.Equals(uEl.Attribute("val")?.Value, "none", StringComparison.OrdinalIgnoreCase);

            PdfColor color = themeColors.ResolveColor(
                fontEl.Element(ns + "color"),
                autoColor: PdfColor.Black,
                customIndexedPalette: customIndexedPalette,
                systemForegroundColor: PdfColor.Black,
                systemBackgroundColor: PdfColor.White) ?? PdfColor.Black;

            fonts.Add(new ExcelFontStyle(name, size, bold, italic, underline, strikethrough, color));
        }

        if (fonts.Count == 0)
        {
            fonts.Add(ExcelFontStyle.Default);
        }

        return fonts;
    }

    private static List<PdfColor?> ParseFills(
        XElement root,
        XNamespace ns,
        ExcelThemeColors themeColors,
        IReadOnlyList<PdfColor>? customIndexedPalette)
    {
        List<PdfColor?> fills = [];
        XElement? fillsEl = root.Element(ns + "fills");
        if (fillsEl is null)
        {
            fills.Add(null);
            return fills;
        }

        foreach (XElement fillEl in fillsEl.Elements(ns + "fill"))
        {
            XElement? patternFill = fillEl.Element(ns + "patternFill");
            if (patternFill is null)
            {
                fills.Add(null);
                continue;
            }

            string patternType = patternFill.Attribute("patternType")?.Value ?? "none";
            if (string.Equals(patternType, "none", StringComparison.OrdinalIgnoreCase))
            {
                fills.Add(null);
                continue;
            }

            if (string.Equals(patternType, "solid", StringComparison.OrdinalIgnoreCase))
            {
                // In SpreadsheetML solid fills, fgColor carries the fill color (bgColor is typically indexed="64").
                PdfColor? fg = themeColors.ResolveColor(
                    patternFill.Element(ns + "fgColor"),
                    autoColor: null,
                    customIndexedPalette: customIndexedPalette,
                    systemForegroundColor: PdfColor.Black,
                    systemBackgroundColor: PdfColor.White);
                fills.Add(fg);
                continue;
            }

            double? density = patternType.ToLowerInvariant() switch
            {
                "gray0625" => 0.0625,
                "gray125" => 0.125,
                "lightgray" => 0.25,
                "mediumgray" => 0.50,
                "darkgray" => 0.75,
                _ => null
            };

            if (density is not null)
            {
                PdfColor fg = themeColors.ResolveColor(
                    patternFill.Element(ns + "fgColor"),
                    autoColor: PdfColor.Black,
                    customIndexedPalette: customIndexedPalette,
                    systemForegroundColor: PdfColor.Black,
                    systemBackgroundColor: PdfColor.White) ?? PdfColor.Black;

                PdfColor bg = themeColors.ResolveColor(
                    patternFill.Element(ns + "bgColor"),
                    autoColor: PdfColor.White,
                    customIndexedPalette: customIndexedPalette,
                    systemForegroundColor: PdfColor.Black,
                    systemBackgroundColor: PdfColor.White) ?? PdfColor.White;

                fills.Add(BlendColors(fg, bg, density.Value));
            }
            else
            {
                // Other hatch patterns: approximate using fgColor if provided, otherwise bgColor.
                PdfColor? fallback = themeColors.ResolveColor(
                    patternFill.Element(ns + "fgColor"),
                    autoColor: null,
                    customIndexedPalette: customIndexedPalette)
                    ?? themeColors.ResolveColor(
                        patternFill.Element(ns + "bgColor"),
                        autoColor: null,
                        customIndexedPalette: customIndexedPalette);
                fills.Add(fallback);
            }
        }

        if (fills.Count == 0)
        {
            fills.Add(null);
        }

        return fills;
    }

    private static List<ExcelBorder> ParseBorders(
        XElement root,
        XNamespace ns,
        ExcelThemeColors themeColors,
        IReadOnlyList<PdfColor>? customIndexedPalette)
    {
        List<ExcelBorder> borders = [];
        XElement? bordersEl = root.Element(ns + "borders");
        if (bordersEl is null)
        {
            borders.Add(ExcelBorder.None);
            return borders;
        }

        foreach (XElement borderEl in bordersEl.Elements(ns + "border"))
        {
            ExcelBorderSide left = ParseBorderSide(
                borderEl.Element(ns + "left") ?? borderEl.Element(ns + "start"),
                ns,
                themeColors,
                customIndexedPalette);
            ExcelBorderSide right = ParseBorderSide(
                borderEl.Element(ns + "right") ?? borderEl.Element(ns + "end"),
                ns,
                themeColors,
                customIndexedPalette);
            ExcelBorderSide top = ParseBorderSide(borderEl.Element(ns + "top"), ns, themeColors, customIndexedPalette);
            ExcelBorderSide bottom = ParseBorderSide(borderEl.Element(ns + "bottom"), ns, themeColors, customIndexedPalette);

            borders.Add(new ExcelBorder(left, right, top, bottom));
        }

        if (borders.Count == 0)
        {
            borders.Add(ExcelBorder.None);
        }

        return borders;
    }

    private static ExcelBorderSide ParseBorderSide(
        XElement? sideEl,
        XNamespace ns,
        ExcelThemeColors themeColors,
        IReadOnlyList<PdfColor>? customIndexedPalette)
    {
        if (sideEl is null)
        {
            return ExcelBorderSide.None;
        }

        string? styleAttr = sideEl.Attribute("style")?.Value;
        ExcelBorderStyle style = ParseBorderStyle(styleAttr);
        if (style == ExcelBorderStyle.None)
        {
            return ExcelBorderSide.None;
        }

        PdfColor color = themeColors.ResolveColor(
            sideEl.Element(ns + "color"),
            autoColor: PdfColor.Black,
            customIndexedPalette: customIndexedPalette,
            systemForegroundColor: PdfColor.Black,
            systemBackgroundColor: PdfColor.White) ?? PdfColor.Black;

        return new ExcelBorderSide(style, color);
    }

    private static ExcelBorderStyle ParseBorderStyle(string? styleAttr)
    {
        if (string.IsNullOrWhiteSpace(styleAttr))
        {
            return ExcelBorderStyle.None;
        }

        return styleAttr.ToLowerInvariant() switch
        {
            "hair" => ExcelBorderStyle.Hair,
            "thin" => ExcelBorderStyle.Thin,
            "dotted" => ExcelBorderStyle.Dotted,
            "dashed" => ExcelBorderStyle.Dashed,
            "dashdot" => ExcelBorderStyle.DashDot,
            "dashdotdot" => ExcelBorderStyle.DashDotDot,
            "medium" => ExcelBorderStyle.Medium,
            "mediumdashed" => ExcelBorderStyle.MediumDashed,
            "mediumdashdot" => ExcelBorderStyle.MediumDashDot,
            "mediumdashdotdot" => ExcelBorderStyle.MediumDashDotDot,
            "slantdashdot" => ExcelBorderStyle.SlantDashDot,
            "thick" => ExcelBorderStyle.Thick,
            "double" => ExcelBorderStyle.Double,
            _ => ExcelBorderStyle.None
        };
    }

    private static List<RawXf> ParseXfList(XElement? container, XNamespace ns)
    {
        List<RawXf> list = [];
        if (container is null)
        {
            return list;
        }

        foreach (XElement xfEl in container.Elements(ns + "xf"))
        {
            list.Add(new RawXf(
                XfId: ParseOptionalInt(xfEl.Attribute("xfId")?.Value),
                NumFmtId: ParseOptionalInt(xfEl.Attribute("numFmtId")?.Value),
                FontId: ParseOptionalInt(xfEl.Attribute("fontId")?.Value),
                FillId: ParseOptionalInt(xfEl.Attribute("fillId")?.Value),
                BorderId: ParseOptionalInt(xfEl.Attribute("borderId")?.Value),
                ApplyNumberFormat: ParseOptionalBool(xfEl.Attribute("applyNumberFormat")?.Value),
                ApplyFont: ParseOptionalBool(xfEl.Attribute("applyFont")?.Value),
                ApplyFill: ParseOptionalBool(xfEl.Attribute("applyFill")?.Value),
                ApplyBorder: ParseOptionalBool(xfEl.Attribute("applyBorder")?.Value),
                ApplyAlignment: ParseOptionalBool(xfEl.Attribute("applyAlignment")?.Value),
                Alignment: ParseAlignmentOverride(xfEl.Element(ns + "alignment"))));
        }

        return list;
    }

    private static RawAlignment? ParseAlignmentOverride(XElement? alignEl)
    {
        if (alignEl is null)
        {
            return null;
        }

        ExcelHorizontalAlignment? horizontal = alignEl.Attribute("horizontal")?.Value?.ToLowerInvariant() switch
        {
            "general" => ExcelHorizontalAlignment.General,
            "left" => ExcelHorizontalAlignment.Left,
            "center" => ExcelHorizontalAlignment.Center,
            "right" => ExcelHorizontalAlignment.Right,
            "fill" => ExcelHorizontalAlignment.Fill,
            "justify" => ExcelHorizontalAlignment.Justify,
            "centercontinuous" => ExcelHorizontalAlignment.CenterContinuous,
            "distributed" => ExcelHorizontalAlignment.Distributed,
            _ => null
        };

        ExcelVerticalAlignment? vertical = alignEl.Attribute("vertical")?.Value?.ToLowerInvariant() switch
        {
            "top" => ExcelVerticalAlignment.Top,
            "center" => ExcelVerticalAlignment.Center,
            "bottom" => ExcelVerticalAlignment.Bottom,
            "justify" => ExcelVerticalAlignment.Justify,
            "distributed" => ExcelVerticalAlignment.Distributed,
            _ => null
        };

        bool? wrapText = ParseOptionalBool(alignEl.Attribute("wrapText")?.Value);
        int? indent = ParseOptionalInt(alignEl.Attribute("indent")?.Value);
        bool? shrinkToFit = ParseOptionalBool(alignEl.Attribute("shrinkToFit")?.Value);
        int? textRotation = ParseOptionalInt(alignEl.Attribute("textRotation")?.Value);

        return new RawAlignment(horizontal, vertical, wrapText, indent, shrinkToFit, textRotation);
    }

    private static int ResolveInheritedIndex(int? directIndex, bool? applyFlag, int inheritedIndex)
    {
        if (applyFlag == false)
        {
            return inheritedIndex;
        }

        if (applyFlag == true)
        {
            return directIndex ?? inheritedIndex;
        }

        // When apply* is omitted: honor explicit non-zero direct index; if direct is 0 or absent, inherit base.
        if (directIndex is > 0)
        {
            return directIndex.Value;
        }

        return inheritedIndex;
    }

    private static ExcelAlignment ResolveAlignment(RawXf xf, RawXf? baseXf)
    {
        RawAlignment? baseAlign = baseXf?.Alignment;
        RawAlignment? childAlign = xf.ApplyAlignment == false ? null : xf.Alignment;

        ExcelHorizontalAlignment horizontal =
            childAlign?.Horizontal ?? baseAlign?.Horizontal ?? ExcelAlignment.Default.Horizontal;
        ExcelVerticalAlignment vertical =
            childAlign?.Vertical ?? baseAlign?.Vertical ?? ExcelAlignment.Default.Vertical;
        bool wrapText =
            childAlign?.WrapText ?? baseAlign?.WrapText ?? ExcelAlignment.Default.WrapText;
        int indent =
            Math.Max(0, childAlign?.Indent ?? baseAlign?.Indent ?? ExcelAlignment.Default.Indent);
        bool shrinkToFit =
            childAlign?.ShrinkToFit ?? baseAlign?.ShrinkToFit ?? ExcelAlignment.Default.ShrinkToFit;
        int textRotation =
            childAlign?.TextRotation ?? baseAlign?.TextRotation ?? ExcelAlignment.Default.TextRotation;

        return new ExcelAlignment(horizontal, vertical, wrapText, indent, shrinkToFit, textRotation);
    }

    private static bool ParseToggleElement(XElement? element)
    {
        if (element is null)
        {
            return false;
        }

        string? val = element.Attribute("val")?.Value;
        if (string.IsNullOrEmpty(val))
        {
            return true;
        }

        return !string.Equals(val, "0", StringComparison.Ordinal) &&
               !string.Equals(val, "false", StringComparison.OrdinalIgnoreCase);
    }

    private static int? ParseOptionalInt(string? value) =>
        int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed)
            ? parsed
            : null;

    private static bool? ParseOptionalBool(string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return null;
        }

        if (string.Equals(value, "1", StringComparison.Ordinal) ||
            string.Equals(value, "true", StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        if (string.Equals(value, "0", StringComparison.Ordinal) ||
            string.Equals(value, "false", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        return null;
    }

    private static PdfColor BlendColors(PdfColor fg, PdfColor bg, double fgWeight)
    {
        double w = Math.Clamp(fgWeight, 0.0, 1.0);
        double inv = 1.0 - w;
        byte r = (byte)Math.Clamp((int)Math.Round((fg.R * w) + (bg.R * inv), MidpointRounding.AwayFromZero), 0, 255);
        byte g = (byte)Math.Clamp((int)Math.Round((fg.G * w) + (bg.G * inv), MidpointRounding.AwayFromZero), 0, 255);
        byte b = (byte)Math.Clamp((int)Math.Round((fg.B * w) + (bg.B * inv), MidpointRounding.AwayFromZero), 0, 255);
        return new PdfColor(r, g, b);
    }

    private static string GetParentFolderPrefix(string partPath)
    {
        string normalized = XlsxPackage.NormalizePartPath(partPath);
        int lastSlash = normalized.LastIndexOf('/');
        return lastSlash >= 0 ? normalized[..(lastSlash + 1)] : string.Empty;
    }

    private sealed record RawAlignment(
        ExcelHorizontalAlignment? Horizontal,
        ExcelVerticalAlignment? Vertical,
        bool? WrapText,
        int? Indent,
        bool? ShrinkToFit,
        int? TextRotation);

    private sealed record RawXf(
        int? XfId,
        int? NumFmtId,
        int? FontId,
        int? FillId,
        int? BorderId,
        bool? ApplyNumberFormat,
        bool? ApplyFont,
        bool? ApplyFill,
        bool? ApplyBorder,
        bool? ApplyAlignment,
        RawAlignment? Alignment);
}
