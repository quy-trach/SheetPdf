using System.Globalization;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Template;

/// <summary>
/// Cached cell display metrics used by <see cref="WorksheetAutoFitter"/> without re-parsing <c>xl/styles.xml</c>.
/// </summary>
internal readonly record struct StyleMetrics(
    double FontSize,
    bool Bold,
    bool WrapText,
    int NumFmtId,
    string? CustomNumFmtCode,
    bool IsDateFormat);

/// <summary>
/// Composes, deduplicates, and caches dynamic <c>xl/styles.xml</c> entries (<c>numFmts</c>, <c>fonts</c>,
/// <c>fills</c>, <c>borders</c>, <c>cellXfs</c>) in strict ISO/IEC 29500-1 <c>CT_Stylesheet</c> element order.
/// </summary>
internal sealed class DynamicStyleComposer
{
    private static readonly string[] StylesheetOrder =
    [
        "numFmts",
        "fonts",
        "fills",
        "borders",
        "cellStyleXfs",
        "cellXfs",
        "cellStyles",
        "dxfs",
        "tableStyles",
        "colors",
        "extLst"
    ];

    private static readonly Dictionary<string, int> BuiltInNumberFormats = new(StringComparer.OrdinalIgnoreCase)
    {
        ["General"] = 0,
        ["0"] = 1,
        ["0.00"] = 2,
        ["#,##0"] = 3,
        ["#,##0.00"] = 4,
        ["0%"] = 9,
        ["0.00%"] = 10,
        ["0.00E+00"] = 11,
        ["@"] = 49
    };

    private readonly StyleSheetInfo _styleInfo;
    private XDocument? _stylesDoc;
    private XNamespace _ns = OpenXmlNamespaces.Main;

    private List<XElement> _fonts = [];
    private List<XElement> _fills = [];
    private List<XElement> _borders = [];
    private List<XElement> _cellXfs = [];

    private readonly Dictionary<string, int> _customNumFmtCodeToId = new(StringComparer.Ordinal);
    private readonly Dictionary<int, string> _numFmtIdToCode = [];
    private int _nextCustomNumFmtId = 164;

    private readonly Dictionary<string, int> _fontKeyToIndex = new(StringComparer.Ordinal);
    private readonly Dictionary<string, int> _fillRgbToIndex = new(StringComparer.Ordinal);
    private readonly Dictionary<string, int> _borderKeyToIndex = new(StringComparer.Ordinal);
    private readonly Dictionary<string, int> _xfKeyToIndex = new(StringComparer.Ordinal);
    private readonly Dictionary<(int BaseStyleIndex, CellStyle Style), int> _resolvedCache = [];
    private readonly Dictionary<int, int> _derivedDateStyles = [];
    private readonly Dictionary<int, StyleMetrics> _metricsCache = [];

    private CellStyle? _lastBase0Style;
    private int _lastBase0StyleIndex = -1;
    private bool _initialized;

    public DynamicStyleComposer(XDocument? stylesDoc, StyleSheetInfo styleInfo)
    {
        _stylesDoc = stylesDoc;
        _styleInfo = styleInfo;
    }

    public XDocument? StylesDocument => _stylesDoc;

    public bool IsModified { get; private set; }

    public int ResolveStyle(int baseStyleIndex, CellStyle? style)
    {
        if (style is null || !style.HasAnyOverride)
        {
            return baseStyleIndex;
        }

        ValidateStyle(style);

        if (baseStyleIndex == 0 && ReferenceEquals(style, _lastBase0Style) && _lastBase0StyleIndex >= 0)
        {
            return _lastBase0StyleIndex;
        }

        (int, CellStyle) cacheKey = (baseStyleIndex, style);
        if (_resolvedCache.TryGetValue(cacheKey, out int cachedIndex))
        {
            if (baseStyleIndex == 0)
            {
                _lastBase0Style = style;
                _lastBase0StyleIndex = cachedIndex;
            }

            return cachedIndex;
        }

        EnsureInitialized();
        XElement root = _stylesDoc!.Root!;
        XElement? baseXf = (baseStyleIndex >= 0 && baseStyleIndex < _cellXfs!.Count)
            ? _cellXfs[baseStyleIndex]
            : (_cellXfs.Count > 0 ? _cellXfs[0] : null);

        int baseNumFmtId = ParseAttrInt(baseXf, "numFmtId", 0);
        int baseFontId = ParseAttrInt(baseXf, "fontId", 0);
        int baseFillId = ParseAttrInt(baseXf, "fillId", 0);
        int baseBorderId = ParseAttrInt(baseXf, "borderId", 0);
        int baseXfId = ParseAttrInt(baseXf, "xfId", 0);

        int numFmtId = style.NumberFormat is not null
            ? ResolveNumberFormat(root, style.NumberFormat)
            : baseNumFmtId;

        int fontId = HasFontOverride(style)
            ? ResolveFont(root, baseFontId, style)
            : baseFontId;

        int fillId = style.BackgroundColor.HasValue
            ? ResolveSolidFill(root, style.BackgroundColor.Value)
            : baseFillId;

        int borderId = HasBorderOverride(style)
            ? ResolveBorder(root, baseBorderId, style)
            : baseBorderId;

        XElement? baseAlign = baseXf?.Element(_ns + "alignment");
        XElement? finalAlign = BuildMergedAlignment(baseAlign, style);

        bool applyNumFmt = style.NumberFormat is not null || IsAttrTrue(baseXf, "applyNumberFormat") || numFmtId != 0;
        bool applyFont = HasFontOverride(style) || IsAttrTrue(baseXf, "applyFont") || fontId != 0;
        bool applyFill = style.BackgroundColor.HasValue || IsAttrTrue(baseXf, "applyFill") || fillId != 0;
        bool applyBorder = HasBorderOverride(style) || IsAttrTrue(baseXf, "applyBorder") || borderId != 0;
        bool applyAlign = finalAlign is not null || IsAttrTrue(baseXf, "applyAlignment");

        string xfKey = BuildXfSignature(
            numFmtId,
            fontId,
            fillId,
            borderId,
            baseXfId,
            applyNumFmt,
            applyFont,
            applyFill,
            applyBorder,
            applyAlign,
            finalAlign);

        if (!_xfKeyToIndex.TryGetValue(xfKey, out int resolvedIndex))
        {
            XElement newXf = new(
                _ns + "xf",
                new XAttribute("numFmtId", numFmtId.ToString(CultureInfo.InvariantCulture)),
                new XAttribute("fontId", fontId.ToString(CultureInfo.InvariantCulture)),
                new XAttribute("fillId", fillId.ToString(CultureInfo.InvariantCulture)),
                new XAttribute("borderId", borderId.ToString(CultureInfo.InvariantCulture)),
                new XAttribute("xfId", baseXfId.ToString(CultureInfo.InvariantCulture)));

            if (applyNumFmt)
            {
                newXf.SetAttributeValue("applyNumberFormat", "1");
            }

            if (applyFont)
            {
                newXf.SetAttributeValue("applyFont", "1");
            }

            if (applyFill)
            {
                newXf.SetAttributeValue("applyFill", "1");
            }

            if (applyBorder)
            {
                newXf.SetAttributeValue("applyBorder", "1");
            }

            if (applyAlign)
            {
                newXf.SetAttributeValue("applyAlignment", "1");
            }

            if (finalAlign is not null)
            {
                newXf.Add(finalAlign);
            }

            XElement cellXfsEl = GetOrCreateSection(root, "cellXfs");
            resolvedIndex = _cellXfs.Count;
            cellXfsEl.Add(newXf);
            _cellXfs.Add(newXf);
            cellXfsEl.SetAttributeValue("count", _cellXfs.Count.ToString(CultureInfo.InvariantCulture));
            _xfKeyToIndex[xfKey] = resolvedIndex;

            _numFmtIdToCode.TryGetValue(numFmtId, out string? customCode);
            _styleInfo.RegisterDynamicStyle(resolvedIndex, numFmtId, customCode);
            IsModified = true;
        }

        _resolvedCache[cacheKey] = resolvedIndex;
        if (baseStyleIndex == 0)
        {
            _lastBase0Style = style;
            _lastBase0StyleIndex = resolvedIndex;
        }

        return resolvedIndex;
    }

    public int ResolveDateStyle(int baseStyleIndex)
    {
        if (_styleInfo.IsDateStyle(baseStyleIndex))
        {
            return baseStyleIndex;
        }

        if (_derivedDateStyles.TryGetValue(baseStyleIndex, out int cached))
        {
            return cached;
        }

        EnsureInitialized();
        XElement root = _stylesDoc!.Root!;
        XElement? baseXf = (baseStyleIndex >= 0 && baseStyleIndex < _cellXfs!.Count)
            ? _cellXfs[baseStyleIndex]
            : null;

        int fontId = ParseAttrInt(baseXf, "fontId", 0);
        int fillId = ParseAttrInt(baseXf, "fillId", 0);
        int borderId = ParseAttrInt(baseXf, "borderId", 0);
        int xfId = ParseAttrInt(baseXf, "xfId", 0);
        XElement? align = baseXf?.Element(_ns + "alignment");
        XElement? alignCopy = align is not null ? new XElement(align) : null;

        string xfKey = BuildXfSignature(
            numFmtId: 14,
            fontId,
            fillId,
            borderId,
            xfId,
            applyNumFmt: true,
            applyFont: IsAttrTrue(baseXf, "applyFont") || fontId != 0,
            applyFill: IsAttrTrue(baseXf, "applyFill") || fillId != 0,
            applyBorder: IsAttrTrue(baseXf, "applyBorder") || borderId != 0,
            applyAlign: alignCopy is not null || IsAttrTrue(baseXf, "applyAlignment"),
            alignCopy);

        if (!_xfKeyToIndex.TryGetValue(xfKey, out int resolvedIndex))
        {
            XElement clonedXf = baseXf is not null
                ? new XElement(baseXf)
                : new XElement(
                    _ns + "xf",
                    new XAttribute("fontId", "0"),
                    new XAttribute("fillId", "0"),
                    new XAttribute("borderId", "0"),
                    new XAttribute("xfId", "0"));

            clonedXf.SetAttributeValue("numFmtId", "14");
            clonedXf.SetAttributeValue("applyNumberFormat", "1");

            XElement cellXfsEl = GetOrCreateSection(root, "cellXfs");
            resolvedIndex = _cellXfs.Count;
            cellXfsEl.Add(clonedXf);
            _cellXfs.Add(clonedXf);
            cellXfsEl.SetAttributeValue("count", _cellXfs.Count.ToString(CultureInfo.InvariantCulture));
            _xfKeyToIndex[xfKey] = resolvedIndex;
            _styleInfo.RegisterDynamicStyle(resolvedIndex, 14, customFormatCode: null);
            IsModified = true;
        }

        _derivedDateStyles[baseStyleIndex] = resolvedIndex;
        return resolvedIndex;
    }

    public StyleMetrics GetStyleMetrics(int styleIndex)
    {
        if (_metricsCache.TryGetValue(styleIndex, out StyleMetrics cached))
        {
            return cached;
        }

        double fontSize = 11.0;
        bool bold = false;
        bool wrapText = false;
        int numFmtId = _styleInfo.GetNumberFormatId(styleIndex);
        string? customCode = _styleInfo.GetCustomNumberFormatCode(styleIndex);
        bool isDate = _styleInfo.IsDateStyle(styleIndex);

        if (_stylesDoc?.Root is not null)
        {
            EnsureInitialized();
            if (styleIndex >= 0 && styleIndex < _cellXfs!.Count)
            {
                XElement xf = _cellXfs[styleIndex];
                int fontId = ParseAttrInt(xf, "fontId", 0);
                if (fontId >= 0 && fontId < _fonts!.Count)
                {
                    XElement fontEl = _fonts[fontId];
                    string? szVal = fontEl.Element(_ns + "sz")?.Attribute("val")?.Value;
                    if (!string.IsNullOrEmpty(szVal) &&
                        double.TryParse(szVal, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsedSz) &&
                        parsedSz > 0)
                    {
                        fontSize = parsedSz;
                    }

                    XElement? bEl = fontEl.Element(_ns + "b");
                    if (bEl is not null)
                    {
                        string? bVal = bEl.Attribute("val")?.Value;
                        bold = bVal is null || (!string.Equals(bVal, "0", StringComparison.Ordinal) &&
                                                !string.Equals(bVal, "false", StringComparison.OrdinalIgnoreCase));
                    }
                }

                XElement? alignEl = xf.Element(_ns + "alignment");
                if (alignEl is not null)
                {
                    string? wrapAttr = alignEl.Attribute("wrapText")?.Value;
                    wrapText = string.Equals(wrapAttr, "1", StringComparison.Ordinal) ||
                               string.Equals(wrapAttr, "true", StringComparison.OrdinalIgnoreCase);
                }
            }
        }

        StyleMetrics metrics = new(fontSize, bold, wrapText, numFmtId, customCode, isDate);
        _metricsCache[styleIndex] = metrics;
        return metrics;
    }

    public void EnsureDefaultWorkbookStylesRegistered(XlsxPackage package, string stylesPartPath, string workbookPartPath)
    {
        if (!IsModified || _stylesDoc is null)
        {
            return;
        }

        bool existed = package.HasPart(stylesPartPath);
        package.SetPartXml(stylesPartPath, _stylesDoc);

        if (!existed)
        {
            string relType = OpenXmlNamespaces.GetRelationshipTypeForNamespace(_ns, "styles");
            package.EnsureContentTypeOverride(
                stylesPartPath,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
            _ = package.EnsureRelationship(workbookPartPath, relType, stylesPartPath);
        }
    }

    private void EnsureInitialized()
    {
        if (_initialized)
        {
            return;
        }

        if (_stylesDoc?.Root is null)
        {
            _ns = OpenXmlNamespaces.Main;
            _stylesDoc = CreateMinimalStylesDocument(_ns);
            IsModified = true;
        }
        else
        {
            _ns = OpenXmlNamespaces.GetSpreadsheetNamespace(_stylesDoc.Root);
        }

        XElement root = _stylesDoc.Root!;

        // 1. Existing custom number formats
        XElement? numFmtsEl = root.Element(_ns + "numFmts");
        if (numFmtsEl is not null)
        {
            foreach (XElement nf in numFmtsEl.Elements(_ns + "numFmt"))
            {
                int id = ParseAttrInt(nf, "numFmtId", -1);
                string? code = nf.Attribute("formatCode")?.Value;
                if (id >= 0 && code is not null)
                {
                    _numFmtIdToCode[id] = code;
                    _customNumFmtCodeToId.TryAdd(code, id);
                    if (id >= _nextCustomNumFmtId)
                    {
                        _nextCustomNumFmtId = id + 1;
                    }
                }
            }
        }

        // 2. Existing fonts
        XElement fontsEl = GetOrCreateSection(root, "fonts");
        _fonts = fontsEl.Elements(_ns + "font").ToList();
        if (_fonts.Count == 0)
        {
            XElement defFont = new(
                _ns + "font",
                new XElement(_ns + "sz", new XAttribute("val", "11")),
                new XElement(_ns + "name", new XAttribute("val", "Calibri")));
            fontsEl.Add(defFont);
            _fonts.Add(defFont);
            fontsEl.SetAttributeValue("count", "1");
            IsModified = true;
        }

        for (int i = 0; i < _fonts.Count; i++)
        {
            XElement f = _fonts[i];
            if (f.Element(_ns + "strike") is null &&
                f.Element(_ns + "vertAlign") is null &&
                f.Element(_ns + "outline") is null &&
                f.Element(_ns + "shadow") is null &&
                f.Element(_ns + "condense") is null &&
                f.Element(_ns + "extend") is null)
            {
                string fKey = BuildFontSignature(
                    f.Element(_ns + "name")?.Attribute("val")?.Value ?? "Calibri",
                    ParseFontSize(f, 11.0),
                    HasEnabledFontFlag(f, "b"),
                    HasEnabledFontFlag(f, "i"),
                    HasEnabledFontFlag(f, "u"),
                    f.Element(_ns + "color"));
                _fontKeyToIndex.TryAdd(fKey, i);
            }
        }

        // 3. Existing fills (OOXML requires index 0 = none, index 1 = gray125)
        XElement fillsEl = GetOrCreateSection(root, "fills");
        _fills = fillsEl.Elements(_ns + "fill").ToList();
        if (_fills.Count == 0)
        {
            XElement noneFill = new(_ns + "fill", new XElement(_ns + "patternFill", new XAttribute("patternType", "none")));
            fillsEl.Add(noneFill);
            _fills.Add(noneFill);
            IsModified = true;
        }

        if (_fills.Count == 1)
        {
            XElement grayFill = new(_ns + "fill", new XElement(_ns + "patternFill", new XAttribute("patternType", "gray125")));
            fillsEl.Add(grayFill);
            _fills.Add(grayFill);
            IsModified = true;
        }

        fillsEl.SetAttributeValue("count", _fills.Count.ToString(CultureInfo.InvariantCulture));
        for (int i = 2; i < _fills.Count; i++)
        {
            XElement? pf = _fills[i].Element(_ns + "patternFill");
            if (pf is not null && string.Equals(pf.Attribute("patternType")?.Value, "solid", StringComparison.OrdinalIgnoreCase))
            {
                string? rgb = pf.Element(_ns + "fgColor")?.Attribute("rgb")?.Value;
                if (!string.IsNullOrEmpty(rgb))
                {
                    _fillRgbToIndex.TryAdd(rgb.ToUpperInvariant(), i);
                }
            }
        }

        // 4. Existing borders
        XElement bordersEl = GetOrCreateSection(root, "borders");
        _borders = bordersEl.Elements(_ns + "border").ToList();
        if (_borders.Count == 0)
        {
            XElement defBorder = new(
                _ns + "border",
                new XElement(_ns + "left"),
                new XElement(_ns + "right"),
                new XElement(_ns + "top"),
                new XElement(_ns + "bottom"),
                new XElement(_ns + "diagonal"));
            bordersEl.Add(defBorder);
            _borders.Add(defBorder);
            bordersEl.SetAttributeValue("count", "1");
            IsModified = true;
        }

        for (int i = 0; i < _borders.Count; i++)
        {
            XElement b = _borders[i];
            if (b.Attribute("diagonalUp") is null && b.Attribute("diagonalDown") is null)
            {
                string bKey = BuildBorderSignature(
                    b.Element(_ns + "left") ?? new XElement(_ns + "left"),
                    b.Element(_ns + "right") ?? new XElement(_ns + "right"),
                    b.Element(_ns + "top") ?? new XElement(_ns + "top"),
                    b.Element(_ns + "bottom") ?? new XElement(_ns + "bottom"));
                _borderKeyToIndex.TryAdd(bKey, i);
            }
        }

        // 5. Existing cellXfs
        XElement cellXfsEl = GetOrCreateSection(root, "cellXfs");
        _cellXfs = cellXfsEl.Elements(_ns + "xf").ToList();
        if (_cellXfs.Count == 0)
        {
            XElement defXf = new(
                _ns + "xf",
                new XAttribute("numFmtId", "0"),
                new XAttribute("fontId", "0"),
                new XAttribute("fillId", "0"),
                new XAttribute("borderId", "0"),
                new XAttribute("xfId", "0"));
            cellXfsEl.Add(defXf);
            _cellXfs.Add(defXf);
            cellXfsEl.SetAttributeValue("count", "1");
            IsModified = true;
        }

        for (int i = 0; i < _cellXfs.Count; i++)
        {
            XElement xf = _cellXfs[i];
            string key = BuildXfSignature(
                ParseAttrInt(xf, "numFmtId", 0),
                ParseAttrInt(xf, "fontId", 0),
                ParseAttrInt(xf, "fillId", 0),
                ParseAttrInt(xf, "borderId", 0),
                ParseAttrInt(xf, "xfId", 0),
                IsAttrTrue(xf, "applyNumberFormat"),
                IsAttrTrue(xf, "applyFont"),
                IsAttrTrue(xf, "applyFill"),
                IsAttrTrue(xf, "applyBorder"),
                IsAttrTrue(xf, "applyAlignment"),
                xf.Element(_ns + "alignment"));
            _xfKeyToIndex.TryAdd(key, i);
        }

        _initialized = true;
    }

    private int ResolveNumberFormat(XElement root, string formatCode)
    {
        if (BuiltInNumberFormats.TryGetValue(formatCode, out int builtInId))
        {
            return builtInId;
        }

        if (_customNumFmtCodeToId.TryGetValue(formatCode, out int existingId))
        {
            return existingId;
        }

        int newId = _nextCustomNumFmtId++;
        XElement numFmtsEl = GetOrCreateSection(root, "numFmts");
        numFmtsEl.Add(new XElement(
            _ns + "numFmt",
            new XAttribute("numFmtId", newId.ToString(CultureInfo.InvariantCulture)),
            new XAttribute("formatCode", formatCode)));

        int count = numFmtsEl.Elements(_ns + "numFmt").Count();
        numFmtsEl.SetAttributeValue("count", count.ToString(CultureInfo.InvariantCulture));

        _customNumFmtCodeToId[formatCode] = newId;
        _numFmtIdToCode[newId] = formatCode;
        IsModified = true;
        return newId;
    }

    private int ResolveFont(XElement root, int baseFontId, CellStyle style)
    {
        XElement? baseFont = (baseFontId >= 0 && baseFontId < _fonts!.Count) ? _fonts[baseFontId] : null;

        bool bold = style.Bold ?? HasEnabledFontFlag(baseFont, "b");
        bool italic = style.Italic ?? HasEnabledFontFlag(baseFont, "i");
        bool underline = style.Underline ?? HasEnabledFontFlag(baseFont, "u");
        double fontSize = style.FontSize ?? ParseFontSize(baseFont, 11.0);
        string fontName = style.FontName ?? baseFont?.Element(_ns + "name")?.Attribute("val")?.Value ?? "Calibri";
        string? colorRgb = style.FontColor.HasValue
            ? FormatArgb(style.FontColor.Value)
            : null;
        XElement? inheritedColorEl = style.FontColor.HasValue ? null : baseFont?.Element(_ns + "color");

        XElement? colorElForKey = colorRgb is not null
            ? new XElement(_ns + "color", new XAttribute("rgb", colorRgb))
            : inheritedColorEl;
        string fontKey = BuildFontSignature(fontName, fontSize, bold, italic, underline, colorElForKey);

        if (_fontKeyToIndex.TryGetValue(fontKey, out int existingIndex))
        {
            return existingIndex;
        }

        XElement newFont = new(_ns + "font");
        if (bold)
        {
            newFont.Add(new XElement(_ns + "b"));
        }

        if (italic)
        {
            newFont.Add(new XElement(_ns + "i"));
        }

        if (underline)
        {
            newFont.Add(new XElement(_ns + "u"));
        }

        newFont.Add(new XElement(_ns + "sz", new XAttribute("val", fontSize.ToString("G6", CultureInfo.InvariantCulture))));

        if (colorRgb is not null)
        {
            newFont.Add(new XElement(_ns + "color", new XAttribute("rgb", colorRgb)));
        }
        else if (inheritedColorEl is not null)
        {
            newFont.Add(new XElement(inheritedColorEl));
        }

        newFont.Add(new XElement(_ns + "name", new XAttribute("val", fontName)));

        XElement? familyEl = baseFont?.Element(_ns + "family");
        if (familyEl is not null && style.FontName is null)
        {
            newFont.Add(new XElement(familyEl));
        }

        XElement? charsetEl = baseFont?.Element(_ns + "charset");
        if (charsetEl is not null && style.FontName is null)
        {
            newFont.Add(new XElement(charsetEl));
        }

        XElement fontsEl = GetOrCreateSection(root, "fonts");
        int newIndex = _fonts.Count;
        fontsEl.Add(newFont);
        _fonts.Add(newFont);
        fontsEl.SetAttributeValue("count", _fonts.Count.ToString(CultureInfo.InvariantCulture));
        _fontKeyToIndex[fontKey] = newIndex;
        IsModified = true;
        return newIndex;
    }

    private int ResolveSolidFill(XElement root, PdfColor color)
    {
        string argb = FormatArgb(color);
        if (_fillRgbToIndex.TryGetValue(argb, out int existingIndex))
        {
            return existingIndex;
        }

        XElement newFill = new(
            _ns + "fill",
            new XElement(
                _ns + "patternFill",
                new XAttribute("patternType", "solid"),
                new XElement(_ns + "fgColor", new XAttribute("rgb", argb)),
                new XElement(_ns + "bgColor", new XAttribute("indexed", "64"))));

        XElement fillsEl = GetOrCreateSection(root, "fills");
        int newIndex = _fills!.Count;
        fillsEl.Add(newFill);
        _fills.Add(newFill);
        fillsEl.SetAttributeValue("count", _fills.Count.ToString(CultureInfo.InvariantCulture));
        _fillRgbToIndex[argb] = newIndex;
        IsModified = true;
        return newIndex;
    }

    private int ResolveBorder(XElement root, int baseBorderId, CellStyle style)
    {
        XElement? baseBorder = (baseBorderId >= 0 && baseBorderId < _borders!.Count) ? _borders[baseBorderId] : null;
        string? colorArgb = style.BorderColor.HasValue ? FormatArgb(style.BorderColor.Value) : null;

        XElement leftEl = BuildBorderEdge("left", baseBorder?.Element(_ns + "left"), style.BorderLeft, colorArgb);
        XElement rightEl = BuildBorderEdge("right", baseBorder?.Element(_ns + "right"), style.BorderRight, colorArgb);
        XElement topEl = BuildBorderEdge("top", baseBorder?.Element(_ns + "top"), style.BorderTop, colorArgb);
        XElement bottomEl = BuildBorderEdge("bottom", baseBorder?.Element(_ns + "bottom"), style.BorderBottom, colorArgb);
        XElement diagEl = baseBorder?.Element(_ns + "diagonal") is XElement d
            ? new XElement(d)
            : new XElement(_ns + "diagonal");

        string key = BuildBorderSignature(leftEl, rightEl, topEl, bottomEl);

        if (_borderKeyToIndex.TryGetValue(key, out int existingIndex))
        {
            return existingIndex;
        }

        XElement newBorder = new(_ns + "border", leftEl, rightEl, topEl, bottomEl, diagEl);
        XElement bordersEl = GetOrCreateSection(root, "borders");
        int newIndex = _borders.Count;
        bordersEl.Add(newBorder);
        _borders.Add(newBorder);
        bordersEl.SetAttributeValue("count", _borders.Count.ToString(CultureInfo.InvariantCulture));
        _borderKeyToIndex[key] = newIndex;
        IsModified = true;
        return newIndex;
    }

    private XElement BuildBorderEdge(
        string edgeName,
        XElement? baseEdge,
        CellBorderStyle? overrideStyle,
        string? overrideColorArgb)
    {
        if (!overrideStyle.HasValue)
        {
            if (baseEdge is null)
            {
                return new XElement(_ns + edgeName);
            }

            XElement cloned = new(baseEdge);
            if (overrideColorArgb is not null && !string.IsNullOrEmpty(cloned.Attribute("style")?.Value))
            {
                cloned.Elements(_ns + "color").Remove();
                cloned.Add(new XElement(_ns + "color", new XAttribute("rgb", overrideColorArgb)));
            }

            return cloned;
        }

        if (overrideStyle.Value == CellBorderStyle.None)
        {
            return new XElement(_ns + edgeName);
        }

        string styleToken = overrideStyle.Value switch
        {
            CellBorderStyle.Thin => "thin",
            CellBorderStyle.Medium => "medium",
            CellBorderStyle.Thick => "thick",
            CellBorderStyle.Dashed => "dashed",
            CellBorderStyle.Dotted => "dotted",
            CellBorderStyle.DoubleLine => "double",
            _ => "thin"
        };

        XElement edge = new(_ns + edgeName, new XAttribute("style", styleToken));
        if (overrideColorArgb is not null)
        {
            edge.Add(new XElement(_ns + "color", new XAttribute("rgb", overrideColorArgb)));
        }
        else
        {
            edge.Add(new XElement(_ns + "color", new XAttribute("auto", "1")));
        }

        return edge;
    }

    private XElement? BuildMergedAlignment(XElement? baseAlign, CellStyle style)
    {
        if (!style.HorizontalAlignment.HasValue && !style.VerticalAlignment.HasValue && !style.WrapText.HasValue)
        {
            return baseAlign is not null ? new XElement(baseAlign) : null;
        }

        XElement merged = baseAlign is not null ? new XElement(baseAlign) : new XElement(_ns + "alignment");

        if (style.HorizontalAlignment.HasValue)
        {
            if (style.HorizontalAlignment.Value == CellHorizontalAlignment.General)
            {
                merged.Attribute("horizontal")?.Remove();
            }
            else
            {
                string h = style.HorizontalAlignment.Value switch
                {
                    CellHorizontalAlignment.Left => "left",
                    CellHorizontalAlignment.Center => "center",
                    CellHorizontalAlignment.Right => "right",
                    CellHorizontalAlignment.Fill => "fill",
                    CellHorizontalAlignment.Justify => "justify",
                    _ => "general"
                };
                merged.SetAttributeValue("horizontal", h);
            }
        }

        if (style.VerticalAlignment.HasValue)
        {
            string v = style.VerticalAlignment.Value switch
            {
                CellVerticalAlignment.Top => "top",
                CellVerticalAlignment.Center => "center",
                CellVerticalAlignment.Bottom => "bottom",
                CellVerticalAlignment.Justify => "justify",
                _ => "bottom"
            };
            merged.SetAttributeValue("vertical", v);
        }

        if (style.WrapText.HasValue)
        {
            if (style.WrapText.Value)
            {
                merged.SetAttributeValue("wrapText", "1");
            }
            else
            {
                merged.Attribute("wrapText")?.Remove();
            }
        }

        return merged.HasAttributes ? merged : null;
    }

    private XElement GetOrCreateSection(XElement root, string sectionLocalName)
    {
        XElement? existing = root.Element(_ns + sectionLocalName);
        if (existing is not null)
        {
            return existing;
        }

        XElement created = new(_ns + sectionLocalName, new XAttribute("count", "0"));
        int targetRank = Array.IndexOf(StylesheetOrder, sectionLocalName);
        XElement? insertBefore = null;

        foreach (XElement child in root.Elements())
        {
            int childRank = Array.IndexOf(StylesheetOrder, child.Name.LocalName);
            if (childRank > targetRank)
            {
                insertBefore = child;
                break;
            }
        }

        if (insertBefore is not null)
        {
            insertBefore.AddBeforeSelf(created);
        }
        else
        {
            root.Add(created);
        }

        return created;
    }

    private static XDocument CreateMinimalStylesDocument(XNamespace ns) =>
        new(
            new XDeclaration("1.0", "UTF-8", "yes"),
            new XElement(
                ns + "styleSheet",
                new XElement(
                    ns + "fonts",
                    new XAttribute("count", "1"),
                    new XElement(
                        ns + "font",
                        new XElement(ns + "sz", new XAttribute("val", "11")),
                        new XElement(ns + "name", new XAttribute("val", "Calibri")))),
                new XElement(
                    ns + "fills",
                    new XAttribute("count", "2"),
                    new XElement(ns + "fill", new XElement(ns + "patternFill", new XAttribute("patternType", "none"))),
                    new XElement(ns + "fill", new XElement(ns + "patternFill", new XAttribute("patternType", "gray125")))),
                new XElement(
                    ns + "borders",
                    new XAttribute("count", "1"),
                    new XElement(
                        ns + "border",
                        new XElement(ns + "left"),
                        new XElement(ns + "right"),
                        new XElement(ns + "top"),
                        new XElement(ns + "bottom"),
                        new XElement(ns + "diagonal"))),
                new XElement(
                    ns + "cellStyleXfs",
                    new XAttribute("count", "1"),
                    new XElement(
                        ns + "xf",
                        new XAttribute("numFmtId", "0"),
                        new XAttribute("fontId", "0"),
                        new XAttribute("fillId", "0"),
                        new XAttribute("borderId", "0"))),
                new XElement(
                    ns + "cellXfs",
                    new XAttribute("count", "1"),
                    new XElement(
                        ns + "xf",
                        new XAttribute("numFmtId", "0"),
                        new XAttribute("fontId", "0"),
                        new XAttribute("fillId", "0"),
                        new XAttribute("borderId", "0"),
                        new XAttribute("xfId", "0")))));

    private static void ValidateStyle(CellStyle style)
    {
        if (style.FontSize.HasValue && (!double.IsFinite(style.FontSize.Value) || style.FontSize.Value <= 0))
        {
            throw new ArgumentOutOfRangeException(
                nameof(style),
                style.FontSize.Value,
                "CellStyle.FontSize must be a finite positive number.");
        }

        if (style.FontName is not null && string.IsNullOrWhiteSpace(style.FontName))
        {
            throw new ArgumentException("CellStyle.FontName cannot be empty or whitespace.", nameof(style));
        }
    }

    private static string BuildFontSignature(
        string fontName,
        double fontSize,
        bool bold,
        bool italic,
        bool underline,
        XElement? colorEl)
    {
        string colorKey = colorEl is not null ? colorEl.ToString(SaveOptions.DisableFormatting) : string.Empty;
        return string.Create(
            CultureInfo.InvariantCulture,
            $"{fontName}|{fontSize:G6}|{bold}|{italic}|{underline}|{colorKey}");
    }

    private static string BuildBorderSignature(XElement leftEl, XElement rightEl, XElement topEl, XElement bottomEl) =>
        string.Concat(
            leftEl.ToString(SaveOptions.DisableFormatting), "|",
            rightEl.ToString(SaveOptions.DisableFormatting), "|",
            topEl.ToString(SaveOptions.DisableFormatting), "|",
            bottomEl.ToString(SaveOptions.DisableFormatting));

    private static bool HasFontOverride(CellStyle style) =>
        style.FontName is not null ||
        style.FontSize.HasValue ||
        style.Bold.HasValue ||
        style.Italic.HasValue ||
        style.Underline.HasValue ||
        style.FontColor.HasValue;

    private static bool HasBorderOverride(CellStyle style) =>
        style.BorderLeft.HasValue ||
        style.BorderRight.HasValue ||
        style.BorderTop.HasValue ||
        style.BorderBottom.HasValue ||
        style.BorderColor.HasValue;

    private bool HasEnabledFontFlag(XElement? fontEl, string localName)
    {
        XElement? el = fontEl?.Element(_ns + localName);
        if (el is null)
        {
            return false;
        }

        string? val = el.Attribute("val")?.Value;
        return val is null ||
               (!string.Equals(val, "0", StringComparison.Ordinal) &&
                !string.Equals(val, "false", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(val, "none", StringComparison.OrdinalIgnoreCase));
    }

    private double ParseFontSize(XElement? fontEl, double fallback)
    {
        string? val = fontEl?.Element(_ns + "sz")?.Attribute("val")?.Value;
        return !string.IsNullOrEmpty(val) &&
               double.TryParse(val, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed) &&
               parsed > 0
            ? parsed
            : fallback;
    }

    private static int ParseAttrInt(XElement? element, string attrName, int fallback)
    {
        string? val = element?.Attribute(attrName)?.Value;
        return !string.IsNullOrEmpty(val) &&
               int.TryParse(val, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed)
            ? parsed
            : fallback;
    }

    private static bool IsAttrTrue(XElement? element, string attrName)
    {
        string? val = element?.Attribute(attrName)?.Value;
        return string.Equals(val, "1", StringComparison.Ordinal) ||
               string.Equals(val, "true", StringComparison.OrdinalIgnoreCase);
    }

    private static string FormatArgb(PdfColor color) =>
        string.Create(CultureInfo.InvariantCulture, $"FF{color.R:X2}{color.G:X2}{color.B:X2}");

    private static string BuildXfSignature(
        int numFmtId,
        int fontId,
        int fillId,
        int borderId,
        int xfId,
        bool applyNumFmt,
        bool applyFont,
        bool applyFill,
        bool applyBorder,
        bool applyAlign,
        XElement? alignEl)
    {
        string alignSig = alignEl is not null ? alignEl.ToString(SaveOptions.DisableFormatting) : string.Empty;
        return string.Create(
            CultureInfo.InvariantCulture,
            $"{numFmtId}|{fontId}|{fillId}|{borderId}|{xfId}|{(applyNumFmt ? 1 : 0)}|{(applyFont ? 1 : 0)}|{(applyFill ? 1 : 0)}|{(applyBorder ? 1 : 0)}|{(applyAlign ? 1 : 0)}|{alignSig}");
    }
}
