using System.Globalization;

namespace SheetPdf;

/// <summary>
/// Context passed to running header/footer callbacks during the final page-numbering pass.
/// </summary>
public readonly record struct PdfPageHeaderFooterContext(
    int PageNumber,
    int TotalPages,
    double ContentLeft,
    double ContentWidth,
    double PageWidth,
    double PageHeight,
    PdfMargins Margins);

/// <summary>
/// High-level multi-page PDF layout engine supporting glyph-accurate multilingual word-wrap,
/// automatic table pagination with repeating headers, running headers/footers with <c>{Page}</c>/<c>{TotalPages}</c>
/// tokens, inline images, and guaranteed zero trailing blank pages.
/// </summary>
public sealed class PdfLayoutDocument
{
    private readonly List<Action<LayoutContext>> _elements = [];

    /// <summary>Gets or sets the paper size used when <see cref="CustomPageSize"/> is not specified. Defaults to <see cref="PaperSize.A4"/>.</summary>
    public PaperSize PaperSize { get; set; } = PaperSize.A4;

    /// <summary>Gets or sets the page orientation. Defaults to <see cref="PageOrientation.Portrait"/>.</summary>
    public PageOrientation Orientation { get; set; } = PageOrientation.Portrait;

    /// <summary>Gets or sets an optional explicit page size overriding <see cref="PaperSize"/> and <see cref="Orientation"/>.</summary>
    public PdfSize? CustomPageSize { get; set; }

    /// <summary>Gets or sets the page margins in PDF points. Defaults to <see cref="PdfMargins.Normal"/> (36 pt).</summary>
    public PdfMargins Margins { get; set; } = PdfMargins.Normal;

    /// <summary>Gets or sets the optional <see cref="FontRegistry"/> used for Unicode TrueType rendering and fallback chains.</summary>
    public FontRegistry? Fonts { get; set; }

    /// <summary>Gets or sets the default font family resolved from <see cref="Fonts"/>.</summary>
    public string? DefaultFontFamily { get; set; }

    /// <summary>Gets or sets the fallback Standard 14 font used when <see cref="Fonts"/> is <see langword="null"/>.</summary>
    public PdfStandardFont DefaultStandardFont { get; set; } = PdfStandardFont.Helvetica;

    /// <summary>Gets or sets the default body font size in PDF points. Defaults to <c>10</c>.</summary>
    public double DefaultFontSize { get; set; } = 10.0;

    /// <summary>Gets or sets the line-height multiplier relative to font size. Defaults to <c>1.3</c>.</summary>
    public double LineHeightMultiplier { get; set; } = 1.3;

    /// <summary>Gets or sets whether TrueType fonts are subsetted in the emitted PDF. Defaults to <see langword="true"/>.</summary>
    public bool SubsetFonts { get; set; } = true;

    /// <summary>Gets or sets whether content streams are compressed with <c>/FlateDecode</c>. Defaults to <see langword="true"/>.</summary>
    public bool CompressStreams { get; set; } = true;

    /// <summary>Gets the PDF document metadata.</summary>
    public PdfMetadata Metadata { get; } = new();

    /// <summary>Reserved top header band height in points (inside the page, below <see cref="PdfMargins.Top"/>). Automatically set when header text is provided.</summary>
    public double HeaderHeight { get; set; }

    /// <summary>Reserved bottom footer band height in points (inside the page, above <see cref="PdfMargins.Bottom"/>). Automatically set when footer text is provided.</summary>
    public double FooterHeight { get; set; }

    /// <summary>Left-aligned running header template (supports <c>{Page}</c> and <c>{TotalPages}</c>).</summary>
    public string? HeaderLeft { get; set; }

    /// <summary>Center-aligned running header template (supports <c>{Page}</c> and <c>{TotalPages}</c>).</summary>
    public string? HeaderCenter { get; set; }

    /// <summary>Right-aligned running header template (supports <c>{Page}</c> and <c>{TotalPages}</c>).</summary>
    public string? HeaderRight { get; set; }

    /// <summary>Left-aligned running footer template (supports <c>{Page}</c> and <c>{TotalPages}</c>).</summary>
    public string? FooterLeft { get; set; }

    /// <summary>Center-aligned running footer template (supports <c>{Page}</c> and <c>{TotalPages}</c>).</summary>
    public string? FooterCenter { get; set; }

    /// <summary>Right-aligned running footer template (supports <c>{Page}</c> and <c>{TotalPages}</c>).</summary>
    public string? FooterRight { get; set; }

    /// <summary>Font size used for running header and footer templates. Defaults to <c>8.5</c>.</summary>
    public double HeaderFooterFontSize { get; set; } = 8.5;

    /// <summary>Text color used for running header and footer templates. Defaults to <see cref="PdfColor.Gray"/>.</summary>
    public PdfColor HeaderFooterColor { get; set; } = PdfColor.Gray;

    /// <summary>Whether to draw a thin divider line below the running header when active. Defaults to <see langword="true"/>.</summary>
    public bool ShowHeaderSeparator { get; set; } = true;

    /// <summary>Whether to draw a thin divider line above the running footer when active. Defaults to <see langword="true"/>.</summary>
    public bool ShowFooterSeparator { get; set; } = true;

    /// <summary>Optional custom callback invoked on every page to draw custom headers (e.g., logos and borders).</summary>
    public Action<PdfPageCanvas, PdfPageHeaderFooterContext>? HeaderRenderer { get; set; }

    /// <summary>Optional custom callback invoked on every page to draw custom footers.</summary>
    public Action<PdfPageCanvas, PdfPageHeaderFooterContext>? FooterRenderer { get; set; }

    /// <summary>
    /// Creates and configures a <see cref="PdfLayoutDocument"/> using a fluent callback.
    /// </summary>
    public static PdfLayoutDocument Create(Action<PdfLayoutDocument> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var layout = new PdfLayoutDocument();
        configure(layout);
        return layout;
    }

    /// <summary>Adds a bold section heading.</summary>
    public PdfLayoutDocument AddHeading(
        string text,
        double fontSize = 13.0,
        PdfColor? color = null,
        PdfTextAlignment alignment = PdfTextAlignment.Left,
        double spaceBefore = 6,
        double spaceAfter = 6)
    {
        ArgumentNullException.ThrowIfNull(text);
        ValidatePositive(fontSize, nameof(fontSize));
        ValidateNonNegative(spaceBefore, nameof(spaceBefore));
        ValidateNonNegative(spaceAfter, nameof(spaceAfter));

        _elements.Add(ctx => ctx.RenderParagraph(text, fontSize, bold: true, italic: false, color ?? PdfColor.Navy, alignment, spaceBefore, spaceAfter));
        return this;
    }

    /// <summary>Adds an automatically wrapped, multi-page-safe text paragraph.</summary>
    public PdfLayoutDocument AddParagraph(
        string text,
        double? fontSize = null,
        bool bold = false,
        bool italic = false,
        PdfColor? color = null,
        PdfTextAlignment alignment = PdfTextAlignment.Left,
        double spaceAfter = 6)
    {
        ArgumentNullException.ThrowIfNull(text);
        if (fontSize.HasValue)
        {
            ValidatePositive(fontSize.Value, nameof(fontSize));
        }

        ValidateNonNegative(spaceAfter, nameof(spaceAfter));

        _elements.Add(ctx => ctx.RenderParagraph(text, fontSize ?? DefaultFontSize, bold, italic, color ?? PdfColor.Black, alignment, spaceBefore: 0, spaceAfter));
        return this;
    }

    /// <summary>Adds an inline JPEG or PNG image scaled proportionally to fit within the content width.</summary>
    public PdfLayoutDocument AddImage(
        PdfImage image,
        double? width = null,
        double? height = null,
        PdfTextAlignment alignment = PdfTextAlignment.Left,
        double spaceAfter = 8)
    {
        ArgumentNullException.ThrowIfNull(image);
        if (width.HasValue)
        {
            ValidatePositive(width.Value, nameof(width));
        }

        if (height.HasValue)
        {
            ValidatePositive(height.Value, nameof(height));
        }

        ValidateNonNegative(spaceAfter, nameof(spaceAfter));

        _elements.Add(ctx => ctx.RenderImage(image, width, height, alignment, spaceAfter));
        return this;
    }

    /// <summary>Adds a horizontal separator rule spanning the content width.</summary>
    public PdfLayoutDocument AddHorizontalRule(
        PdfColor? color = null,
        double thickness = 0.5,
        PdfLineStyle lineStyle = PdfLineStyle.Solid,
        double spaceBefore = 4,
        double spaceAfter = 8)
    {
        ValidatePositive(thickness, nameof(thickness));
        ValidateNonNegative(spaceBefore, nameof(spaceBefore));
        ValidateNonNegative(spaceAfter, nameof(spaceAfter));

        _elements.Add(ctx => ctx.RenderHorizontalRule(color ?? PdfColor.LightGray, thickness, lineStyle, spaceBefore, spaceAfter));
        return this;
    }

    /// <summary>Adds vertical blank spacing in PDF points (no-op at the very top of a fresh page).</summary>
    public PdfLayoutDocument AddSpacing(double points)
    {
        if (!double.IsFinite(points) || points < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(points), points, "Spacing must be finite and non-negative.");
        }

        _elements.Add(ctx => ctx.AddSpacing(points));
        return this;
    }

    /// <summary>
    /// Adds a custom fixed-height block drawn directly onto the active <see cref="PdfPageCanvas"/>.
    /// Callback receives <c>(canvas, contentLeft, topY, contentWidth)</c>.
    /// </summary>
    public PdfLayoutDocument AddCustomBlock(
        double height,
        Action<PdfPageCanvas, double, double, double> draw,
        double spaceAfter = 8)
    {
        ArgumentNullException.ThrowIfNull(draw);
        if (!double.IsFinite(height) || height <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(height), height, "Block height must be finite and greater than zero.");
        }

        _elements.Add(ctx => ctx.RenderCustomBlock(height, draw, spaceAfter));
        return this;
    }

    /// <summary>Adds a multi-page auto-paginating table with wrapped cells and optional repeating header row.</summary>
    public PdfLayoutDocument AddTable(PdfTable table, double spaceAfter = 10)
    {
        ArgumentNullException.ThrowIfNull(table);
        _elements.Add(ctx => ctx.RenderTable(table, spaceAfter));
        return this;
    }

    /// <summary>
    /// Requests a page break before the next content element.
    /// Ignored if the current page is empty or no further content follows, preventing trailing blank pages.
    /// </summary>
    public PdfLayoutDocument AddPageBreak()
    {
        _elements.Add(static ctx => ctx.RequestPageBreak());
        return this;
    }

    /// <summary>
    /// Lays out all elements across pages, renders running headers/footers with exact total page counts,
    /// and returns the finalized <see cref="PdfDocument"/>.
    /// </summary>
    public PdfDocument Build()
    {
        if (!double.IsFinite(DefaultFontSize) || DefaultFontSize <= 0)
        {
            throw new InvalidOperationException("DefaultFontSize must be finite and greater than zero.");
        }

        if (!double.IsFinite(LineHeightMultiplier) || LineHeightMultiplier <= 0)
        {
            throw new InvalidOperationException("LineHeightMultiplier must be finite and greater than zero.");
        }

        if (!double.IsFinite(HeaderHeight) || HeaderHeight < 0 || !double.IsFinite(FooterHeight) || FooterHeight < 0)
        {
            throw new InvalidOperationException("HeaderHeight and FooterHeight must be finite and non-negative.");
        }

        PdfSize pageSize = CustomPageSize ?? PdfSize.FromPaperSize(PaperSize, Orientation);
        double effectiveHeaderHeight = ResolveEffectiveHeaderHeight();
        double effectiveFooterHeight = ResolveEffectiveFooterHeight();

        double contentWidth = pageSize.Width - Margins.Left - Margins.Right;
        double contentTop = Margins.Top + effectiveHeaderHeight;
        double contentBottom = pageSize.Height - Margins.Bottom - effectiveFooterHeight;

        if (contentWidth <= 10 || contentBottom - contentTop <= 20)
        {
            throw new InvalidOperationException(
                "Page margins and header/footer heights leave insufficient drawable content area.");
        }

        var doc = new PdfDocument
        {
            SubsetFonts = SubsetFonts,
            CompressStreams = CompressStreams
        };

        doc.Metadata.Title = Metadata.Title;
        doc.Metadata.Author = Metadata.Author;
        doc.Metadata.Subject = Metadata.Subject;
        doc.Metadata.Keywords = Metadata.Keywords;
        doc.Metadata.Creator = Metadata.Creator;
        doc.Metadata.Producer = Metadata.Producer;
        doc.Metadata.CreationDate = Metadata.CreationDate;

        var ctx = new LayoutContext(this, doc, pageSize, contentTop, contentBottom, contentWidth);
        foreach (Action<LayoutContext> element in _elements)
        {
            element(ctx);
        }

        // Ensure at least one page exists if the document had zero content elements.
        if (doc.Pages.Count == 0)
        {
            doc.AddPage(pageSize);
        }

        // Second pass: render running headers and footers now that TotalPages is exact.
        RenderRunningHeadersAndFooters(doc, pageSize, effectiveHeaderHeight, effectiveFooterHeight, contentWidth);
        return doc;
    }

    /// <summary>Builds and saves the laid-out PDF document to disk.</summary>
    public void Save(string filePath) => Build().Save(filePath);

    /// <summary>Builds and writes the laid-out PDF document to a stream.</summary>
    public void Save(Stream stream) => Build().Save(stream);

    /// <summary>Builds and returns the laid-out PDF document as a byte array.</summary>
    public byte[] ToBytes() => Build().ToBytes();

    private static void ValidatePositive(double value, string paramName)
    {
        if (!double.IsFinite(value) || value <= 0)
        {
            throw new ArgumentOutOfRangeException(paramName, value, "Value must be finite and greater than zero.");
        }
    }

    private static void ValidateNonNegative(double value, string paramName)
    {
        if (!double.IsFinite(value) || value < 0)
        {
            throw new ArgumentOutOfRangeException(paramName, value, "Value must be finite and non-negative.");
        }
    }

    private double ResolveEffectiveHeaderHeight()
    {
        if (HeaderHeight > 0)
        {
            return HeaderHeight;
        }

        bool hasHeader = HeaderRenderer is not null
            || !string.IsNullOrEmpty(HeaderLeft)
            || !string.IsNullOrEmpty(HeaderCenter)
            || !string.IsNullOrEmpty(HeaderRight);

        return hasHeader ? 24.0 : 0.0;
    }

    private double ResolveEffectiveFooterHeight()
    {
        if (FooterHeight > 0)
        {
            return FooterHeight;
        }

        bool hasFooter = FooterRenderer is not null
            || !string.IsNullOrEmpty(FooterLeft)
            || !string.IsNullOrEmpty(FooterCenter)
            || !string.IsNullOrEmpty(FooterRight);

        return hasFooter ? 24.0 : 0.0;
    }

    private void RenderRunningHeadersAndFooters(
        PdfDocument doc,
        PdfSize pageSize,
        double headerH,
        double footerH,
        double contentW)
    {
        int totalPages = doc.Pages.Count;
        bool hasHeaderText = !string.IsNullOrEmpty(HeaderLeft)
            || !string.IsNullOrEmpty(HeaderCenter)
            || !string.IsNullOrEmpty(HeaderRight);
        bool hasFooterText = !string.IsNullOrEmpty(FooterLeft)
            || !string.IsNullOrEmpty(FooterCenter)
            || !string.IsNullOrEmpty(FooterRight);

        for (int i = 0; i < totalPages; i++)
        {
            PdfPageCanvas page = doc.Pages[i];
            int pageNumber = i + 1;
            var hfCtx = new PdfPageHeaderFooterContext(
                pageNumber,
                totalPages,
                Margins.Left,
                contentW,
                pageSize.Width,
                pageSize.Height,
                Margins);

            if (HeaderRenderer is not null)
            {
                HeaderRenderer(page, hfCtx);
            }
            else if (hasHeaderText && headerH > 0)
            {
                double baselineY = Margins.Top + Math.Min(headerH - 8, HeaderFooterFontSize + 2);
                DrawHeaderFooterLine(page, HeaderLeft, Margins.Left, baselineY, contentW, PdfTextAlignment.Left, pageNumber, totalPages);
                DrawHeaderFooterLine(page, HeaderCenter, Margins.Left, baselineY, contentW, PdfTextAlignment.Center, pageNumber, totalPages);
                DrawHeaderFooterLine(page, HeaderRight, Margins.Left, baselineY, contentW, PdfTextAlignment.Right, pageNumber, totalPages);

                if (ShowHeaderSeparator)
                {
                    double ruleY = Margins.Top + headerH - 4;
                    page.DrawLine(Margins.Left, ruleY, Margins.Left + contentW, ruleY, PdfColor.LightGray, 0.5);
                }
            }

            if (FooterRenderer is not null)
            {
                FooterRenderer(page, hfCtx);
            }
            else if (hasFooterText && footerH > 0)
            {
                double footerTop = pageSize.Height - Margins.Bottom - footerH;
                if (ShowFooterSeparator)
                {
                    page.DrawLine(Margins.Left, footerTop + 4, Margins.Left + contentW, footerTop + 4, PdfColor.LightGray, 0.5);
                }

                double baselineY = footerTop + 4 + HeaderFooterFontSize + 4;
                DrawHeaderFooterLine(page, FooterLeft, Margins.Left, baselineY, contentW, PdfTextAlignment.Left, pageNumber, totalPages);
                DrawHeaderFooterLine(page, FooterCenter, Margins.Left, baselineY, contentW, PdfTextAlignment.Center, pageNumber, totalPages);
                DrawHeaderFooterLine(page, FooterRight, Margins.Left, baselineY, contentW, PdfTextAlignment.Right, pageNumber, totalPages);
            }
        }
    }

    private void DrawHeaderFooterLine(
        PdfPageCanvas page,
        string? template,
        double x,
        double baselineY,
        double maxWidth,
        PdfTextAlignment alignment,
        int pageNumber,
        int totalPages)
    {
        if (string.IsNullOrEmpty(template))
        {
            return;
        }

        string text = template
            .Replace("{Page}", pageNumber.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal)
            .Replace("{TotalPages}", totalPages.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal);

        if (Fonts is not null)
        {
            page.DrawText(text, x, baselineY, maxWidth, HeaderFooterFontSize, alignment, Fonts, DefaultFontFamily, bold: false, italic: false, HeaderFooterColor);
        }
        else
        {
            page.DrawText(text, x, baselineY, maxWidth, HeaderFooterFontSize, alignment, DefaultStandardFont, HeaderFooterColor);
        }
    }

    private sealed class LayoutContext
    {
        private readonly PdfLayoutDocument _owner;
        private readonly PdfDocument _doc;
        private readonly PdfSize _pageSize;
        private readonly double _contentTop;
        private readonly double _contentBottom;
        private readonly double _contentWidth;

        private PdfPageCanvas? _currentPage;
        private double _cursorY;
        private bool _pageHasContent;
        private bool _pendingPageBreak;

        public LayoutContext(
            PdfLayoutDocument owner,
            PdfDocument doc,
            PdfSize pageSize,
            double contentTop,
            double contentBottom,
            double contentWidth)
        {
            _owner = owner;
            _doc = doc;
            _pageSize = pageSize;
            _contentTop = contentTop;
            _contentBottom = contentBottom;
            _contentWidth = contentWidth;
            _cursorY = contentTop;
        }

        public void RequestPageBreak()
        {
            if (_pageHasContent)
            {
                _pendingPageBreak = true;
            }
        }

        public void AddSpacing(double points)
        {
            if (!_pageHasContent || _pendingPageBreak)
            {
                return;
            }

            if (_cursorY + points <= _contentBottom)
            {
                _cursorY += points;
            }
            else
            {
                _pendingPageBreak = true;
            }
        }

        public void RenderHorizontalRule(PdfColor color, double thickness, PdfLineStyle lineStyle, double spaceBefore, double spaceAfter)
        {
            double totalNeeded = (_pageHasContent ? spaceBefore : 0) + thickness;
            EnsurePageForBlock(totalNeeded);

            if (_pageHasContent && spaceBefore > 0)
            {
                _cursorY += spaceBefore;
            }

            double y = _cursorY + (thickness / 2.0);
            _currentPage!.DrawLine(_owner.Margins.Left, y, _owner.Margins.Left + _contentWidth, y, color, thickness, lineStyle);
            _cursorY += thickness + spaceAfter;
            _pageHasContent = true;
        }

        public void RenderCustomBlock(double height, Action<PdfPageCanvas, double, double, double> draw, double spaceAfter)
        {
            EnsurePageForBlock(height);
            draw(_currentPage!, _owner.Margins.Left, _cursorY, _contentWidth);
            _cursorY += height + spaceAfter;
            _pageHasContent = true;
        }

        public void RenderImage(PdfImage image, double? width, double? height, PdfTextAlignment alignment, double spaceAfter)
        {
            double drawW;
            double drawH;

            if (width.HasValue && height.HasValue)
            {
                drawW = width.Value;
                drawH = height.Value;
            }
            else if (width.HasValue)
            {
                drawW = width.Value;
                drawH = drawW / image.AspectRatio;
            }
            else if (height.HasValue)
            {
                drawH = height.Value;
                drawW = drawH * image.AspectRatio;
            }
            else
            {
                // Default 96 DPI -> 72 pt/in, clamped cleanly to contentWidth.
                drawW = Math.Min(_contentWidth, image.PixelWidth * 72.0 / 96.0);
                drawH = drawW / image.AspectRatio;
            }

            if (drawW > _contentWidth)
            {
                double shrink = _contentWidth / drawW;
                drawW *= shrink;
                drawH *= shrink;
            }

            double maxAvailH = _contentBottom - _contentTop;
            if (drawH > maxAvailH)
            {
                double shrink = maxAvailH / drawH;
                drawW *= shrink;
                drawH *= shrink;
            }

            EnsurePageForBlock(drawH);

            double x = alignment switch
            {
                PdfTextAlignment.Left => _owner.Margins.Left,
                PdfTextAlignment.Center => _owner.Margins.Left + ((_contentWidth - drawW) / 2.0),
                PdfTextAlignment.Right => _owner.Margins.Left + _contentWidth - drawW,
                _ => _owner.Margins.Left
            };

            _currentPage!.DrawImage(image, x, _cursorY, drawW, drawH);
            _cursorY += drawH + spaceAfter;
            _pageHasContent = true;
        }

        public void RenderParagraph(
            string text,
            double fontSize,
            bool bold,
            bool italic,
            PdfColor color,
            PdfTextAlignment alignment,
            double spaceBefore,
            double spaceAfter)
        {
            double lineHeight = fontSize * _owner.LineHeightMultiplier;
            IReadOnlyList<PdfFont>? chain = ResolveChain(family: null, bold, italic);
            PdfStandardFont stdFont = ResolveStandardFont(bold, italic);

            IReadOnlyList<string> lines = chain is not null
                ? PdfTextWrapper.Wrap(text, _contentWidth, fontSize, chain)
                : PdfTextWrapper.Wrap(text, _contentWidth, fontSize, stdFont);

            if (_pageHasContent && !_pendingPageBreak && spaceBefore > 0)
            {
                if (_cursorY + spaceBefore + lineHeight <= _contentBottom)
                {
                    _cursorY += spaceBefore;
                }
                else
                {
                    _pendingPageBreak = true;
                }
            }

            double ascentOffset = GetAscentOffset(chain, fontSize);

            foreach (string line in lines)
            {
                EnsurePageForBlock(lineHeight);
                if (line.Length > 0)
                {
                    double baselineY = _cursorY + ascentOffset;
                    DrawLineWithResolvedFont(_currentPage!, line, _owner.Margins.Left, baselineY, _contentWidth, fontSize, alignment, chain, stdFont, color);
                }

                _cursorY += lineHeight;
                _pageHasContent = true;
            }

            if (spaceAfter > 0)
            {
                AddSpacing(spaceAfter);
            }
        }

        public void RenderTable(PdfTable table, double spaceAfter)
        {
            if (table.Columns.Count == 0)
            {
                return;
            }

            double[] colWidths = ResolveColumnWidths(table.Columns, _contentWidth);

            PreparedRow? headerRow = table.ShowHeader
                ? PrepareHeaderRow(table, colWidths)
                : null;

            var bodyRows = new List<PreparedRow>(table.Rows.Count);
            for (int r = 0; r < table.Rows.Count; r++)
            {
                bodyRows.Add(PrepareBodyRow(table, table.Rows[r], r, colWidths));
            }

            // Avoid orphaning the table header at the very bottom of a page:
            // require space for header + first body row (if any) when current page already has content.
            double initialNeeded = (headerRow?.Height ?? 0) + (bodyRows.Count > 0 ? bodyRows[0].Height : 0);
            if (_pageHasContent && !_pendingPageBreak && _cursorY + initialNeeded > _contentBottom)
            {
                _pendingPageBreak = true;
            }

            EnsurePageActive();

            if (headerRow is not null)
            {
                DrawPreparedRow(_currentPage!, table, headerRow, _owner.Margins.Left, _cursorY);
                _cursorY += headerRow.Height;
                _pageHasContent = true;
            }

            for (int i = 0; i < bodyRows.Count; i++)
            {
                PreparedRow row = bodyRows[i];
                if (_pageHasContent && _cursorY + row.Height > _contentBottom + 0.01)
                {
                    StartNewPage();
                    if (headerRow is not null && table.RepeatHeader)
                    {
                        DrawPreparedRow(_currentPage!, table, headerRow, _owner.Margins.Left, _cursorY);
                        _cursorY += headerRow.Height;
                        _pageHasContent = true;
                    }
                }

                DrawPreparedRow(_currentPage!, table, row, _owner.Margins.Left, _cursorY);
                _cursorY += row.Height;
                _pageHasContent = true;
            }

            if (spaceAfter > 0)
            {
                AddSpacing(spaceAfter);
            }
        }

        private PreparedRow PrepareHeaderRow(PdfTable table, double[] colWidths)
        {
            var cells = new PdfTableCell[table.Columns.Count];
            for (int c = 0; c < table.Columns.Count; c++)
            {
                PdfTableColumn col = table.Columns[c];
                cells[c] = new PdfTableCell(col.Header)
                {
                    Alignment = col.HeaderAlignment ?? col.Alignment
                };
            }

            return PrepareRowCore(table, cells, table.HeaderStyle, rowBackground: null, rowMinHeight: null, colWidths);
        }

        private PreparedRow PrepareBodyRow(PdfTable table, PdfTableRow row, int rowIndex, double[] colWidths)
        {
            PdfColor? rowBg = row.BackgroundColor
                ?? (rowIndex % 2 == 1 ? table.AlternateRowColor : table.BodyStyle.BackgroundColor);

            return PrepareRowCore(table, row.Cells, table.BodyStyle, rowBg, row.MinHeight, colWidths);
        }

        private PreparedRow PrepareRowCore(
            PdfTable table,
            IReadOnlyList<PdfTableCell> cells,
            PdfCellStyle baseStyle,
            PdfColor? rowBackground,
            double? rowMinHeight,
            double[] colWidths)
        {
            var preparedCells = new List<PreparedCell>(cells.Count);
            double maxHeight = rowMinHeight ?? table.MinRowHeight;
            int colCursor = 0;
            double xOffset = 0;

            for (int i = 0; i < cells.Count && colCursor < colWidths.Length; i++)
            {
                PdfTableCell cell = cells[i];
                int span = Math.Clamp(cell.ColSpan, 1, colWidths.Length - colCursor);

                double cellW = 0;
                for (int s = 0; s < span; s++)
                {
                    cellW += colWidths[colCursor + s];
                }

                double fontSize = cell.FontSize ?? baseStyle.FontSize;
                bool bold = cell.Bold ?? baseStyle.Bold;
                bool italic = cell.Italic ?? baseStyle.Italic;
                PdfColor textColor = cell.TextColor ?? baseStyle.TextColor;
                PdfColor? fillColor = cell.BackgroundColor ?? rowBackground ?? baseStyle.BackgroundColor;
                PdfTextAlignment align = cell.Alignment ?? table.Columns[colCursor].Alignment;

                IReadOnlyList<PdfFont>? chain = ResolveChain(baseStyle.FontFamily, bold, italic);
                PdfStandardFont stdFont = ResolveStandardFont(bold, italic);

                double innerW = Math.Max(4.0, cellW - (baseStyle.PaddingHorizontal * 2));
                IReadOnlyList<string> wrapped = chain is not null
                    ? PdfTextWrapper.Wrap(cell.Text, innerW, fontSize, chain)
                    : PdfTextWrapper.Wrap(cell.Text, innerW, fontSize, stdFont);

                double lineH = fontSize * _owner.LineHeightMultiplier;
                double textBlockH = wrapped.Count * lineH;
                double neededH = textBlockH + (baseStyle.PaddingVertical * 2);
                if (neededH > maxHeight)
                {
                    maxHeight = neededH;
                }

                preparedCells.Add(new PreparedCell(
                    xOffset,
                    cellW,
                    wrapped,
                    fontSize,
                    lineH,
                    GetAscentOffset(chain, fontSize),
                    align,
                    baseStyle.VerticalAlignment,
                    baseStyle.PaddingHorizontal,
                    baseStyle.PaddingVertical,
                    textColor,
                    fillColor,
                    chain,
                    stdFont));

                xOffset += cellW;
                colCursor += span;
            }

            // Fill trailing empty cells if row supplied fewer cells than columns so grid borders remain complete.
            while (colCursor < colWidths.Length)
            {
                double cellW = colWidths[colCursor];
                preparedCells.Add(new PreparedCell(
                    xOffset,
                    cellW,
                    [string.Empty],
                    baseStyle.FontSize,
                    baseStyle.FontSize * _owner.LineHeightMultiplier,
                    baseStyle.FontSize * 0.8,
                    table.Columns[colCursor].Alignment,
                    baseStyle.VerticalAlignment,
                    baseStyle.PaddingHorizontal,
                    baseStyle.PaddingVertical,
                    baseStyle.TextColor,
                    rowBackground ?? baseStyle.BackgroundColor,
                    null,
                    ResolveStandardFont(baseStyle.Bold, baseStyle.Italic)));

                xOffset += cellW;
                colCursor++;
            }

            return new PreparedRow(maxHeight, preparedCells);
        }

        private static void DrawPreparedRow(PdfPageCanvas page, PdfTable table, PreparedRow row, double tableLeft, double rowTop)
        {
            foreach (PreparedCell cell in row.Cells)
            {
                double cx = tableLeft + cell.XOffset;
                PdfColor? stroke = table.BorderWidth > 0 ? table.BorderColor : null;
                page.DrawRectangle(cx, rowTop, cell.Width, row.Height, cell.FillColor, stroke, Math.Max(0.1, table.BorderWidth));

                if (cell.Lines.Count == 1 && cell.Lines[0].Length == 0)
                {
                    continue;
                }

                double textBlockH = cell.Lines.Count * cell.LineHeight;
                double startY = cell.VerticalAlignment switch
                {
                    PdfVerticalAlignment.Top => rowTop + cell.PaddingVertical,
                    PdfVerticalAlignment.Bottom => rowTop + row.Height - cell.PaddingVertical - textBlockH,
                    _ => rowTop + ((row.Height - textBlockH) / 2.0)
                };

                double innerX = cx + cell.PaddingHorizontal;
                double innerW = Math.Max(1.0, cell.Width - (cell.PaddingHorizontal * 2));

                page.WithClip(cx + 0.5, rowTop + 0.5, Math.Max(0, cell.Width - 1.0), Math.Max(0, row.Height - 1.0), clipped =>
                {
                    for (int li = 0; li < cell.Lines.Count; li++)
                    {
                        string line = cell.Lines[li];
                        if (line.Length == 0)
                        {
                            continue;
                        }

                        double baselineY = startY + (li * cell.LineHeight) + cell.AscentOffset;
                        DrawLineWithResolvedFont(clipped, line, innerX, baselineY, innerW, cell.FontSize, cell.Alignment, cell.FontChain, cell.StandardFont, cell.TextColor);
                    }
                });
            }
        }

        private static void DrawLineWithResolvedFont(
            PdfPageCanvas page,
            string line,
            double x,
            double baselineY,
            double maxWidth,
            double fontSize,
            PdfTextAlignment alignment,
            IReadOnlyList<PdfFont>? chain,
            PdfStandardFont stdFont,
            PdfColor color)
        {
            if (chain is not null)
            {
                page.DrawText(line, x, baselineY, maxWidth, fontSize, alignment, chain, color);
            }
            else
            {
                page.DrawText(line, x, baselineY, maxWidth, fontSize, alignment, stdFont, color);
            }
        }

        private static double[] ResolveColumnWidths(IReadOnlyList<PdfTableColumn> columns, double totalWidth)
        {
            double[] widths = new double[columns.Count];
            double fixedSum = 0;
            double totalWeight = 0;

            for (int i = 0; i < columns.Count; i++)
            {
                if (columns[i].Width.HasValue)
                {
                    fixedSum += columns[i].Width!.Value;
                }
                else
                {
                    totalWeight += columns[i].Weight;
                }
            }

            if (totalWeight > 0)
            {
                double remaining = Math.Max(0, totalWidth - fixedSum);
                for (int i = 0; i < columns.Count; i++)
                {
                    widths[i] = columns[i].Width ?? (remaining * columns[i].Weight / totalWeight);
                }
            }
            else if (fixedSum > 0)
            {
                // All fixed widths: scale down proportionally only if they overflow totalWidth.
                double scale = fixedSum > totalWidth ? totalWidth / fixedSum : 1.0;
                for (int i = 0; i < columns.Count; i++)
                {
                    widths[i] = columns[i].Width!.Value * scale;
                }
            }

            return widths;
        }

        private IReadOnlyList<PdfFont>? ResolveChain(string? family, bool bold, bool italic)
        {
            if (_owner.Fonts is null)
            {
                return null;
            }

            return _owner.Fonts.ResolveChain(family ?? _owner.DefaultFontFamily, bold, italic);
        }

        private PdfStandardFont ResolveStandardFont(bool bold, bool italic)
        {
            return (_owner.DefaultStandardFont, bold, italic) switch
            {
                (PdfStandardFont.Courier or PdfStandardFont.CourierBold, true, _) => PdfStandardFont.CourierBold,
                (PdfStandardFont.Courier or PdfStandardFont.CourierBold, false, _) => PdfStandardFont.Courier,
                (PdfStandardFont.TimesRoman or PdfStandardFont.TimesBold, true, _) => PdfStandardFont.TimesBold,
                (PdfStandardFont.TimesRoman or PdfStandardFont.TimesBold, false, _) => PdfStandardFont.TimesRoman,
                (_, true, true) => PdfStandardFont.HelveticaBoldOblique,
                (_, true, false) => PdfStandardFont.HelveticaBold,
                (_, false, true) => PdfStandardFont.HelveticaOblique,
                _ => PdfStandardFont.Helvetica
            };
        }

        private static double GetAscentOffset(IReadOnlyList<PdfFont>? chain, double fontSize)
        {
            if (chain is { Count: > 0 })
            {
                return chain[0].GetAscent(fontSize);
            }

            return fontSize * 0.8;
        }

        private void EnsurePageActive()
        {
            if (_currentPage is null || _pendingPageBreak)
            {
                StartNewPage();
            }
        }

        private void EnsurePageForBlock(double blockHeight)
        {
            if (_currentPage is null || _pendingPageBreak)
            {
                StartNewPage();
                return;
            }

            if (_pageHasContent && _cursorY + blockHeight > _contentBottom + 0.01)
            {
                StartNewPage();
            }
        }

        private void StartNewPage()
        {
            _currentPage = _doc.AddPage(_pageSize);
            _cursorY = _contentTop;
            _pageHasContent = false;
            _pendingPageBreak = false;
        }

        private sealed record PreparedRow(double Height, List<PreparedCell> Cells);

        private sealed record PreparedCell(
            double XOffset,
            double Width,
            IReadOnlyList<string> Lines,
            double FontSize,
            double LineHeight,
            double AscentOffset,
            PdfTextAlignment Alignment,
            PdfVerticalAlignment VerticalAlignment,
            double PaddingHorizontal,
            double PaddingVertical,
            PdfColor TextColor,
            PdfColor? FillColor,
            IReadOnlyList<PdfFont>? FontChain,
            PdfStandardFont StandardFont);
    }
}
