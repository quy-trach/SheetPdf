using System.Globalization;
using System.Text;
using SheetPdf.Pdf;

namespace SheetPdf;

/// <summary>
/// Top-down 2D vector and text drawing surface for a single PDF page.
/// Coordinates are measured in PDF points (<c>1 pt = 1/72 inch</c>) with origin <c>(0, 0)</c> at the top-left corner,
/// automatically converted to ISO 32000 bottom-up coordinates when emitting PDF content stream operators.
/// </summary>
public sealed class PdfPageCanvas
{
    private readonly StringBuilder _content = new(512);
    private readonly HashSet<PdfStandardFont> _usedStandardFonts = [];
    private readonly List<PdfFont> _usedTrueTypeFonts = [];
    private readonly Dictionary<PdfFont, string> _trueTypeFontResourceNames = new(ReferenceEqualityComparer.Instance);
    private readonly Dictionary<PdfFont, Dictionary<ushort, int>> _usedGlyphsByFont = new(ReferenceEqualityComparer.Instance);
    private readonly List<PdfImage> _usedImages = [];
    private readonly Dictionary<PdfImage, string> _imageResourceNames = new(ReferenceEqualityComparer.Instance);
    private readonly Stack<GraphicsState> _stateStack = new();
    private GraphicsState _state = GraphicsState.Default;

    internal PdfPageCanvas(PdfSize size)
    {
        Size = size;
    }

    /// <summary>
    /// Gets the page dimensions in PDF points.
    /// </summary>
    public PdfSize Size { get; }

    /// <summary>
    /// Gets the page width in PDF points.
    /// </summary>
    public double Width => Size.Width;

    /// <summary>
    /// Gets the page height in PDF points.
    /// </summary>
    public double Height => Size.Height;

    internal int GraphicsStateDepth => _stateStack.Count;

    internal IReadOnlyCollection<PdfStandardFont> UsedStandardFonts => _usedStandardFonts;

    internal IReadOnlyList<PdfFont> UsedTrueTypeFonts => _usedTrueTypeFonts;

    internal string GetTrueTypeFontResourceName(PdfFont font) => _trueTypeFontResourceNames[font];

    internal IReadOnlyDictionary<ushort, int> GetUsedGlyphs(PdfFont font) => _usedGlyphsByFont[font];

    internal IReadOnlyList<PdfImage> UsedImages => _usedImages;

    internal string GetImageResourceName(PdfImage image) => _imageResourceNames[image];

    /// <summary>
    /// Pushes the current PDF graphics state onto the stack (<c>q</c>).
    /// Must be paired with <see cref="RestoreState"/>.
    /// </summary>
    public void SaveState()
    {
        _stateStack.Push(_state);
        _content.Append("q\n");
    }

    /// <summary>
    /// Pops the most recently saved PDF graphics state (<c>Q</c>).
    /// </summary>
    public void RestoreState()
    {
        if (_stateStack.Count == 0)
        {
            throw new InvalidOperationException("RestoreState cannot be called without a matching SaveState.");
        }

        _state = _stateStack.Pop();
        _content.Append("Q\n");
    }

    /// <summary>
    /// Intersects the current clipping region with the specified rectangle (<c>re W n</c>).
    /// Call inside <see cref="SaveState"/>/<see cref="RestoreState"/> or use <see cref="WithClip"/> to limit scope.
    /// </summary>
    public void ClipRectangle(double x, double y, double width, double height)
    {
        ValidateCoordinate(x, nameof(x));
        ValidateCoordinate(y, nameof(y));
        ValidateNonNegative(width, nameof(width));
        ValidateNonNegative(height, nameof(height));

        double pdfY = ToPdfRectY(y, height);
        _content.AppendFormat(
            CultureInfo.InvariantCulture,
            "{0} {1} {2} {3} re W n\n",
            PdfFormatting.FormatNumber(x),
            PdfFormatting.FormatNumber(pdfY),
            PdfFormatting.FormatNumber(width),
            PdfFormatting.FormatNumber(height));
    }

    /// <summary>
    /// Executes <paramref name="draw"/> within a scoped rectangular clipping region,
    /// automatically saving and restoring graphics state.
    /// </summary>
    public void WithClip(double x, double y, double width, double height, Action<PdfPageCanvas> draw)
    {
        ArgumentNullException.ThrowIfNull(draw);

        SaveState();
        try
        {
            ClipRectangle(x, y, width, height);
            draw(this);
        }
        finally
        {
            RestoreState();
        }
    }

    /// <summary>
    /// Draws a straight line segment between <c>(x1, y1)</c> and <c>(x2, y2)</c> in top-down coordinates.
    /// </summary>
    public void DrawLine(
        double x1,
        double y1,
        double x2,
        double y2,
        PdfColor color,
        double lineWidth = 0.5,
        PdfLineStyle lineStyle = PdfLineStyle.Solid)
    {
        ValidateCoordinate(x1, nameof(x1));
        ValidateCoordinate(y1, nameof(y1));
        ValidateCoordinate(x2, nameof(x2));
        ValidateCoordinate(y2, nameof(y2));
        ValidatePositive(lineWidth, nameof(lineWidth));

        EnsureStrokeState(color, lineWidth, lineStyle);
        _content.AppendFormat(
            CultureInfo.InvariantCulture,
            "{0} {1} m {2} {3} l S\n",
            PdfFormatting.FormatNumber(x1),
            PdfFormatting.FormatNumber(ToPdfY(y1)),
            PdfFormatting.FormatNumber(x2),
            PdfFormatting.FormatNumber(ToPdfY(y2)));
    }

    /// <summary>
    /// Fills a rectangle at <c>(x, y)</c> with size <c>(width, height)</c> in top-down coordinates.
    /// </summary>
    public void FillRectangle(double x, double y, double width, double height, PdfColor fillColor)
        => DrawRectangle(x, y, width, height, fillColor, strokeColor: null);

    /// <summary>
    /// Draws the outline border of a rectangle at <c>(x, y)</c> with size <c>(width, height)</c>.
    /// </summary>
    public void StrokeRectangle(
        double x,
        double y,
        double width,
        double height,
        PdfColor strokeColor,
        double lineWidth = 0.5,
        PdfLineStyle lineStyle = PdfLineStyle.Solid)
        => DrawRectangle(x, y, width, height, fillColor: null, strokeColor, lineWidth, lineStyle);

    /// <summary>
    /// Draws a rectangle with optional fill and/or stroke in a single PDF path operation (<c>f</c>, <c>S</c>, or <c>B</c>).
    /// </summary>
    public void DrawRectangle(
        double x,
        double y,
        double width,
        double height,
        PdfColor? fillColor,
        PdfColor? strokeColor,
        double lineWidth = 0.5,
        PdfLineStyle lineStyle = PdfLineStyle.Solid)
    {
        ValidateCoordinate(x, nameof(x));
        ValidateCoordinate(y, nameof(y));
        ValidateNonNegative(width, nameof(width));
        ValidateNonNegative(height, nameof(height));

        if (!fillColor.HasValue && !strokeColor.HasValue)
        {
            return;
        }

        if (strokeColor.HasValue)
        {
            ValidatePositive(lineWidth, nameof(lineWidth));
            EnsureStrokeState(strokeColor.Value, lineWidth, lineStyle);
        }

        if (fillColor.HasValue)
        {
            EnsureFillColor(fillColor.Value);
        }

        string paintOp = (fillColor.HasValue, strokeColor.HasValue) switch
        {
            (true, true) => "B",
            (true, false) => "f",
            (false, true) => "S",
            _ => string.Empty
        };

        double pdfY = ToPdfRectY(y, height);
        _content.AppendFormat(
            CultureInfo.InvariantCulture,
            "{0} {1} {2} {3} re {4}\n",
            PdfFormatting.FormatNumber(x),
            PdfFormatting.FormatNumber(pdfY),
            PdfFormatting.FormatNumber(width),
            PdfFormatting.FormatNumber(height),
            paintOp);
    }

    /// <summary>
    /// Draws a JPEG or PNG <see cref="PdfImage"/> inside the specified top-down bounding rectangle <c>(x, y, width, height)</c>.
    /// </summary>
    public void DrawImage(PdfImage image, double x, double y, double width, double height)
    {
        ArgumentNullException.ThrowIfNull(image);
        ValidateCoordinate(x, nameof(x));
        ValidateCoordinate(y, nameof(y));
        ValidatePositive(width, nameof(width));
        ValidatePositive(height, nameof(height));

        string resourceName = RegisterImage(image);
        double pdfRectY = ToPdfRectY(y, height);

        _content.AppendFormat(
            CultureInfo.InvariantCulture,
            "q\n{0} 0 0 {1} {2} {3} cm\n/{4} Do\nQ\n",
            PdfFormatting.FormatNumber(width),
            PdfFormatting.FormatNumber(height),
            PdfFormatting.FormatNumber(x),
            PdfFormatting.FormatNumber(pdfRectY),
            resourceName);
    }

    /// <summary>
    /// Draws a <see cref="PdfImage"/> scaled proportionally to fit within <c>(maxWidth, maxHeight)</c>
    /// without distortion, aligned horizontally within <c>[x, x + maxWidth]</c>.
    /// </summary>
    public void DrawImageFit(
        PdfImage image,
        double x,
        double y,
        double maxWidth,
        double maxHeight,
        PdfTextAlignment horizontalAlignment = PdfTextAlignment.Left)
    {
        ArgumentNullException.ThrowIfNull(image);
        ValidateCoordinate(x, nameof(x));
        ValidateCoordinate(y, nameof(y));
        ValidatePositive(maxWidth, nameof(maxWidth));
        ValidatePositive(maxHeight, nameof(maxHeight));

        double scale = Math.Min(maxWidth / image.PixelWidth, maxHeight / image.PixelHeight);
        double drawW = image.PixelWidth * scale;
        double drawH = image.PixelHeight * scale;

        double drawX = horizontalAlignment switch
        {
            PdfTextAlignment.Left => x,
            PdfTextAlignment.Center => x + ((maxWidth - drawW) / 2.0),
            PdfTextAlignment.Right => x + maxWidth - drawW,
            _ => throw new ArgumentOutOfRangeException(nameof(horizontalAlignment), horizontalAlignment, "Unsupported horizontal alignment.")
        };

        DrawImage(image, drawX, y, drawW, drawH);
    }

    /// <summary>
    /// Draws single-line text using a Standard 14 Type 1 font at the specified left edge and baseline Y coordinate
    /// (measured downward from the top of the page).
    /// </summary>
    public void DrawText(
        string text,
        double x,
        double baselineY,
        double fontSize,
        PdfStandardFont font = PdfStandardFont.Helvetica,
        PdfColor? color = null)
    {
        ArgumentNullException.ThrowIfNull(text);
        ValidateCoordinate(x, nameof(x));
        ValidateCoordinate(baselineY, nameof(baselineY));
        ValidatePositive(fontSize, nameof(fontSize));

        if (text.Length == 0)
        {
            return;
        }

        _usedStandardFonts.Add(font);
        EnsureFillColor(color ?? PdfColor.Black);

        string resourceName = PdfStandardFontMetrics.GetResourceName(font);
        string encoded = PdfFormatting.FormatWinAnsiLiteralString(text);

        _content.AppendFormat(
            CultureInfo.InvariantCulture,
            "BT /{0} {1} Tf {2} {3} Td {4} Tj ET\n",
            resourceName,
            PdfFormatting.FormatNumber(fontSize),
            PdfFormatting.FormatNumber(x),
            PdfFormatting.FormatNumber(ToPdfY(baselineY)),
            encoded);
    }

    /// <summary>
    /// Draws horizontally aligned single-line text within <c>[x, x + maxWidth]</c> using a Standard 14 Type 1 font.
    /// </summary>
    public void DrawText(
        string text,
        double x,
        double baselineY,
        double maxWidth,
        double fontSize,
        PdfTextAlignment alignment,
        PdfStandardFont font = PdfStandardFont.Helvetica,
        PdfColor? color = null)
    {
        ArgumentNullException.ThrowIfNull(text);
        ValidateCoordinate(x, nameof(x));
        ValidateCoordinate(baselineY, nameof(baselineY));
        ValidateNonNegative(maxWidth, nameof(maxWidth));
        ValidatePositive(fontSize, nameof(fontSize));

        if (text.Length == 0)
        {
            return;
        }

        double drawX = alignment switch
        {
            PdfTextAlignment.Left => x,
            PdfTextAlignment.Center => x + ((maxWidth - MeasureTextWidth(text, fontSize, font)) / 2.0),
            PdfTextAlignment.Right => x + maxWidth - MeasureTextWidth(text, fontSize, font),
            _ => throw new ArgumentOutOfRangeException(nameof(alignment), alignment, "Unsupported text alignment.")
        };

        DrawText(text, drawX, baselineY, fontSize, font, color);
    }

    /// <summary>
    /// Draws single-line Unicode text using an embedded TrueType (<c>.ttf</c>/<c>.ttc</c>) <see cref="PdfFont"/>
    /// at the specified left edge and baseline Y coordinate (measured downward from the top of the page).
    /// Applies Unicode NFC normalization automatically for Vietnamese and multilingual scripts.
    /// </summary>
    public void DrawText(
        string text,
        double x,
        double baselineY,
        double fontSize,
        PdfFont font,
        PdfColor? color = null)
    {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(font);
        ValidateCoordinate(x, nameof(x));
        ValidateCoordinate(baselineY, nameof(baselineY));
        ValidatePositive(fontSize, nameof(fontSize));

        if (text.Length == 0)
        {
            return;
        }

        string normalized = PdfFont.NormalizeSingleLineText(text);
        if (normalized.Length == 0)
        {
            return;
        }

        (string resourceName, Dictionary<ushort, int> usedGlyphs) = RegisterTrueTypeFont(font);
        EnsureFillColor(color ?? PdfColor.Black);

        var hexGlyphs = new StringBuilder(normalized.Length * 4);
        foreach (Rune rune in normalized.EnumerateRunes())
        {
            ushort gid = font.GetGlyphId(rune.Value);
            if (gid != 0)
            {
                if (!usedGlyphs.TryGetValue(gid, out int existingCp) || (existingCp == 0x00A0 && rune.Value == 0x0020))
                {
                    usedGlyphs[gid] = rune.Value;
                }
            }

            hexGlyphs.Append(gid.ToString("X4", CultureInfo.InvariantCulture));
        }

        _content.AppendFormat(
            CultureInfo.InvariantCulture,
            "BT /{0} {1} Tf {2} {3} Td <{4}> Tj ET\n",
            resourceName,
            PdfFormatting.FormatNumber(fontSize),
            PdfFormatting.FormatNumber(x),
            PdfFormatting.FormatNumber(ToPdfY(baselineY)),
            hexGlyphs);
    }

    /// <summary>
    /// Draws horizontally aligned single-line Unicode text within <c>[x, x + maxWidth]</c>
    /// using an embedded TrueType <see cref="PdfFont"/>.
    /// </summary>
    public void DrawText(
        string text,
        double x,
        double baselineY,
        double maxWidth,
        double fontSize,
        PdfTextAlignment alignment,
        PdfFont font,
        PdfColor? color = null)
    {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(font);
        ValidateCoordinate(x, nameof(x));
        ValidateCoordinate(baselineY, nameof(baselineY));
        ValidateNonNegative(maxWidth, nameof(maxWidth));
        ValidatePositive(fontSize, nameof(fontSize));

        if (text.Length == 0)
        {
            return;
        }

        double drawX = alignment switch
        {
            PdfTextAlignment.Left => x,
            PdfTextAlignment.Center => x + ((maxWidth - font.MeasureTextWidth(text, fontSize)) / 2.0),
            PdfTextAlignment.Right => x + maxWidth - font.MeasureTextWidth(text, fontSize),
            _ => throw new ArgumentOutOfRangeException(nameof(alignment), alignment, "Unsupported text alignment.")
        };

        DrawText(text, drawX, baselineY, fontSize, font, color);
    }

    /// <summary>
    /// Draws single-line multilingual Unicode text using an ordered fallback <paramref name="fontChain"/>,
    /// automatically switching fonts per character inside a single PDF text block (<c>BT ... ET</c>)
    /// so mixed Latin/Vietnamese/CJK lines render and copy seamlessly.
    /// </summary>
    public void DrawText(
        string text,
        double x,
        double baselineY,
        double fontSize,
        IReadOnlyList<PdfFont> fontChain,
        PdfColor? color = null)
    {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(fontChain);
        if (fontChain.Count == 0)
        {
            throw new ArgumentException("Font fallback chain must contain at least one font.", nameof(fontChain));
        }

        ValidateCoordinate(x, nameof(x));
        ValidateCoordinate(baselineY, nameof(baselineY));
        ValidatePositive(fontSize, nameof(fontSize));

        if (text.Length == 0)
        {
            return;
        }

        List<PdfTextRun> runs = FontRegistry.SegmentText(text, fontChain);
        if (runs.Count == 0)
        {
            return;
        }

        if (runs.Count == 1)
        {
            DrawText(runs[0].Text, x, baselineY, fontSize, runs[0].Font, color);
            return;
        }

        EnsureFillColor(color ?? PdfColor.Black);
        string sizeText = PdfFormatting.FormatNumber(fontSize);

        _content.AppendFormat(
            CultureInfo.InvariantCulture,
            "BT {0} {1} Td",
            PdfFormatting.FormatNumber(x),
            PdfFormatting.FormatNumber(ToPdfY(baselineY)));

        foreach (PdfTextRun run in runs)
        {
            (string resourceName, Dictionary<ushort, int> usedGlyphs) = RegisterTrueTypeFont(run.Font);
            var hexGlyphs = new StringBuilder(run.Text.Length * 4);

            foreach (Rune rune in run.Text.EnumerateRunes())
            {
                ushort gid = run.Font.GetGlyphId(rune.Value);
                if (gid != 0)
                {
                    if (!usedGlyphs.TryGetValue(gid, out int existingCp) || (existingCp == 0x00A0 && rune.Value == 0x0020))
                    {
                        usedGlyphs[gid] = rune.Value;
                    }
                }

                hexGlyphs.Append(gid.ToString("X4", CultureInfo.InvariantCulture));
            }

            _content.AppendFormat(
                CultureInfo.InvariantCulture,
                " /{0} {1} Tf <{2}> Tj",
                resourceName,
                sizeText,
                hexGlyphs);
        }

        _content.Append(" ET\n");
    }

    /// <summary>
    /// Draws horizontally aligned single-line multilingual Unicode text within <c>[x, x + maxWidth]</c>
    /// using an ordered fallback <paramref name="fontChain"/>.
    /// </summary>
    public void DrawText(
        string text,
        double x,
        double baselineY,
        double maxWidth,
        double fontSize,
        PdfTextAlignment alignment,
        IReadOnlyList<PdfFont> fontChain,
        PdfColor? color = null)
    {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(fontChain);
        if (fontChain.Count == 0)
        {
            throw new ArgumentException("Font fallback chain must contain at least one font.", nameof(fontChain));
        }

        ValidateCoordinate(x, nameof(x));
        ValidateCoordinate(baselineY, nameof(baselineY));
        ValidateNonNegative(maxWidth, nameof(maxWidth));
        ValidatePositive(fontSize, nameof(fontSize));

        if (text.Length == 0)
        {
            return;
        }

        double drawX = alignment switch
        {
            PdfTextAlignment.Left => x,
            PdfTextAlignment.Center => x + ((maxWidth - FontRegistry.MeasureTextWidth(text, fontSize, fontChain)) / 2.0),
            PdfTextAlignment.Right => x + maxWidth - FontRegistry.MeasureTextWidth(text, fontSize, fontChain),
            _ => throw new ArgumentOutOfRangeException(nameof(alignment), alignment, "Unsupported text alignment.")
        };

        DrawText(text, drawX, baselineY, fontSize, fontChain, color);
    }

    /// <summary>
    /// Draws single-line multilingual Unicode text resolving the primary font and fallback chain from <paramref name="fonts"/>.
    /// </summary>
    public void DrawText(
        string text,
        double x,
        double baselineY,
        double fontSize,
        FontRegistry fonts,
        string? fontFamily = null,
        bool bold = false,
        bool italic = false,
        PdfColor? color = null)
    {
        ArgumentNullException.ThrowIfNull(fonts);
        IReadOnlyList<PdfFont> chain = fonts.ResolveChain(fontFamily, bold, italic);
        DrawText(text, x, baselineY, fontSize, chain, color);
    }

    /// <summary>
    /// Draws horizontally aligned single-line multilingual Unicode text within <c>[x, x + maxWidth]</c>,
    /// resolving the primary font and fallback chain from <paramref name="fonts"/>.
    /// </summary>
    public void DrawText(
        string text,
        double x,
        double baselineY,
        double maxWidth,
        double fontSize,
        PdfTextAlignment alignment,
        FontRegistry fonts,
        string? fontFamily = null,
        bool bold = false,
        bool italic = false,
        PdfColor? color = null)
    {
        ArgumentNullException.ThrowIfNull(fonts);
        IReadOnlyList<PdfFont> chain = fonts.ResolveChain(fontFamily, bold, italic);
        DrawText(text, x, baselineY, maxWidth, fontSize, alignment, chain, color);
    }

    /// <summary>
    /// Measures the advance width in PDF points of <paramref name="text"/> rendered with a Standard 14 Type 1 font.
    /// </summary>
    public static double MeasureTextWidth(
        string text,
        double fontSize,
        PdfStandardFont font = PdfStandardFont.Helvetica)
    {
        ArgumentNullException.ThrowIfNull(text);
        ValidatePositive(fontSize, nameof(fontSize));

        return PdfStandardFontMetrics.MeasureWidth(text, fontSize, font);
    }

    /// <summary>
    /// Measures the exact advance width in PDF points of <paramref name="text"/> rendered with a TrueType <see cref="PdfFont"/>.
    /// </summary>
    public static double MeasureTextWidth(string text, double fontSize, PdfFont font)
    {
        ArgumentNullException.ThrowIfNull(font);
        return font.MeasureTextWidth(text, fontSize);
    }

    /// <summary>
    /// Measures the exact combined advance width in PDF points of <paramref name="text"/> across a fallback font chain.
    /// </summary>
    public static double MeasureTextWidth(string text, double fontSize, IReadOnlyList<PdfFont> fontChain)
        => FontRegistry.MeasureTextWidth(text, fontSize, fontChain);

    /// <summary>
    /// Measures the exact combined advance width in PDF points of <paramref name="text"/> using a <see cref="FontRegistry"/>.
    /// </summary>
    public static double MeasureTextWidth(
        string text,
        double fontSize,
        FontRegistry fonts,
        string? fontFamily = null,
        bool bold = false,
        bool italic = false)
    {
        ArgumentNullException.ThrowIfNull(fonts);
        return fonts.MeasureTextWidth(text, fontSize, fontFamily, bold, italic);
    }

    internal byte[] GetContentBytes() => Encoding.ASCII.GetBytes(_content.ToString());

    internal string GetContentText() => _content.ToString();

    private (string ResourceName, Dictionary<ushort, int> UsedGlyphs) RegisterTrueTypeFont(PdfFont font)
    {
        if (!_trueTypeFontResourceNames.TryGetValue(font, out string? resName))
        {
            _usedTrueTypeFonts.Add(font);
            resName = string.Create(CultureInfo.InvariantCulture, $"TF{_usedTrueTypeFonts.Count}");
            _trueTypeFontResourceNames[font] = resName;
            _usedGlyphsByFont[font] = [];
        }

        return (resName, _usedGlyphsByFont[font]);
    }

    private string RegisterImage(PdfImage image)
    {
        if (!_imageResourceNames.TryGetValue(image, out string? resName))
        {
            _usedImages.Add(image);
            resName = string.Create(CultureInfo.InvariantCulture, $"Im{_usedImages.Count}");
            _imageResourceNames[image] = resName;
        }

        return resName;
    }

    private double ToPdfY(double topY) => Height - topY;

    private double ToPdfRectY(double topY, double height) => Height - topY - height;

    private void EnsureFillColor(PdfColor color)
    {
        if (_state.FillColor == color)
        {
            return;
        }

        _content.Append(PdfFormatting.FormatRgb(color));
        _content.Append(" rg\n");
        _state = _state with { FillColor = color };
    }

    private void EnsureStrokeState(PdfColor color, double lineWidth, PdfLineStyle lineStyle)
    {
        if (_state.StrokeColor != color)
        {
            _content.Append(PdfFormatting.FormatRgb(color));
            _content.Append(" RG\n");
            _state = _state with { StrokeColor = color };
        }

        if (_state.LineWidth is null || Math.Abs(_state.LineWidth.Value - lineWidth) > 0.0001)
        {
            _content.Append(PdfFormatting.FormatNumber(lineWidth));
            _content.Append(" w\n");
            _state = _state with { LineWidth = lineWidth };
        }

        if (_state.LineStyle != lineStyle)
        {
            string dashPattern = lineStyle switch
            {
                PdfLineStyle.Solid => "[] 0 d\n",
                PdfLineStyle.Dashed => "[4 2] 0 d\n",
                PdfLineStyle.Dotted => "[1 2] 0 d\n",
                PdfLineStyle.DashDot => "[4 2 1 2] 0 d\n",
                _ => throw new ArgumentOutOfRangeException(nameof(lineStyle), lineStyle, "Unsupported line style.")
            };

            _content.Append(dashPattern);
            _state = _state with { LineStyle = lineStyle };
        }
    }

    private static void ValidateCoordinate(double value, string paramName)
    {
        if (!double.IsFinite(value))
        {
            throw new ArgumentOutOfRangeException(paramName, value, "Coordinate must be a finite number.");
        }
    }

    private static void ValidateNonNegative(double value, string paramName)
    {
        if (!double.IsFinite(value) || value < 0)
        {
            throw new ArgumentOutOfRangeException(paramName, value, "Dimension must be finite and non-negative.");
        }
    }

    private static void ValidatePositive(double value, string paramName)
    {
        if (!double.IsFinite(value) || value <= 0)
        {
            throw new ArgumentOutOfRangeException(paramName, value, "Value must be finite and greater than zero.");
        }
    }

    private readonly record struct GraphicsState(
        PdfColor? FillColor,
        PdfColor? StrokeColor,
        double? LineWidth,
        PdfLineStyle LineStyle)
    {
        // PDF initial graphics state defaults (ISO 32000-1 §8.4.1): black fill/stroke, 1.0 pt line width, solid dash.
        public static GraphicsState Default => new(
            FillColor: PdfColor.Black,
            StrokeColor: PdfColor.Black,
            LineWidth: 1.0,
            LineStyle: PdfLineStyle.Solid);
    }
}
