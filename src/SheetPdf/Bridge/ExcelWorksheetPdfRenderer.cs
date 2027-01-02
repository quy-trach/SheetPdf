using System.Globalization;
using System.Text;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Bridge;

/// <summary>
/// Renders one or more OpenXML worksheets from a <see cref="WorkbookStructure"/> into a <see cref="PdfDocument"/>,
/// faithfully reproducing Excel grid geometry, merged cells, colors, borders, alignments, wrapped row heights,
/// embedded drawing images, <c>FitToPagesWide</c> scaling, multi-page pagination, repeating <c>Print_Titles</c>,
/// and native Excel headers/footers.
/// </summary>
internal sealed class ExcelWorksheetPdfRenderer
{
    private const double CellPaddingHorizontalPt = 2.5;
    private const double CellPaddingVerticalPt = 2.0;
    private const double LineHeightMultiplier = 1.22;
    private const double MinShrinkFontSizePt = 4.0;
    private static readonly PdfColor GridLineColor = new(0xD9, 0xD9, 0xD9);

    public static PdfDocument Render(
        WorkbookStructure workbook,
        PdfExportOptions? options = null,
        Func<WorksheetDescriptor, CellAddress, FormulaValue?>? formulaValueResolver = null)
    {
        ArgumentNullException.ThrowIfNull(workbook);

        PdfExportOptions effectiveOptions = options ?? new PdfExportOptions();
        ExcelStyleSheet styleSheet = ExcelStyleSheet.Load(workbook);
        FontRegistry? fonts = ResolveFontRegistry(effectiveOptions);
        RenderFontCache? fontCache = fonts is not null ? new RenderFontCache(fonts) : null;

        List<(WorksheetDescriptor Descriptor, int OriginalIndex)> targetSheets = SelectTargetWorksheets(workbook, effectiveOptions);
        if (targetSheets.Count == 0)
        {
            throw new InvalidDataException("Workbook does not contain any visible worksheets to export to PDF.");
        }

        XDocument? workbookDoc = workbook.Package.LoadPartXml(workbook.WorkbookPartPath);
        List<SheetRenderPlan> sheetPlans = new(targetSheets.Count);

        foreach ((WorksheetDescriptor desc, int origIndex) in targetSheets)
        {
            ExcelWorksheetModel model = ExcelWorksheetModel.Load(workbook, desc, origIndex, styleSheet, workbookDoc);
            SheetRenderPlan plan = BuildSheetRenderPlan(model, styleSheet, fontCache, effectiveOptions, formulaValueResolver);
            sheetPlans.Add(plan);
        }

        int totalPages = sheetPlans.Sum(p => p.Pages.Count);
        PdfDocument document = new()
        {
            SubsetFonts = effectiveOptions.SubsetFonts
        };

        if (effectiveOptions.Metadata is { } meta)
        {
            document.Metadata.Title = meta.Title;
            document.Metadata.Author = meta.Author;
            document.Metadata.Subject = meta.Subject;
            document.Metadata.Keywords = meta.Keywords;
            document.Metadata.Creator = meta.Creator;
            document.Metadata.Producer = meta.Producer;
            document.Metadata.CreationDate = meta.CreationDate;
        }

        int currentPageNumber = 0;
        foreach (SheetRenderPlan plan in sheetPlans)
        {
            for (int sheetPageIdx = 0; sheetPageIdx < plan.Pages.Count; sheetPageIdx++)
            {
                currentPageNumber++;
                PdfPageCanvas canvas = document.AddPage(plan.PageSize);
                DrawPage(canvas, plan, plan.Pages[sheetPageIdx], currentPageNumber, totalPages, isFirstPageOfSheet: sheetPageIdx == 0, fontCache, effectiveOptions);
            }
        }

        return document;
    }

    private static List<(WorksheetDescriptor Descriptor, int OriginalIndex)> SelectTargetWorksheets(
        WorkbookStructure workbook,
        PdfExportOptions options)
    {
        List<(WorksheetDescriptor, int)> result = [];
        if (!string.IsNullOrWhiteSpace(options.SheetName))
        {
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                if (string.Equals(workbook.Worksheets[i].Name, options.SheetName, StringComparison.OrdinalIgnoreCase))
                {
                    result.Add((workbook.Worksheets[i], i));
                    return result;
                }
            }

            throw new ArgumentException($"Worksheet '{options.SheetName}' was not found.", nameof(options));
        }

        if (options.SheetIndex.HasValue)
        {
            int idx = options.SheetIndex.Value;
            if (idx < 0 || idx >= workbook.Worksheets.Count)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(options),
                    idx,
                    $"Worksheet index {idx} is out of range (workbook contains {workbook.Worksheets.Count} worksheet(s)).");
            }

            result.Add((workbook.Worksheets[idx], idx));
            return result;
        }

        for (int i = 0; i < workbook.Worksheets.Count; i++)
        {
            if (!workbook.Worksheets[i].IsHidden)
            {
                result.Add((workbook.Worksheets[i], i));
            }
        }

        return result;
    }

    private static FontRegistry? ResolveFontRegistry(PdfExportOptions options)
    {
        if (options.Fonts is not null)
        {
            return options.Fonts.RegisteredFonts.Count > 0 ? options.Fonts : null;
        }

        FontRegistry systemFonts = new FontRegistry().UseSystemFonts();
        return systemFonts.RegisteredFonts.Count > 0 ? systemFonts : null;
    }

    private static SheetRenderPlan BuildSheetRenderPlan(
        ExcelWorksheetModel model,
        ExcelStyleSheet styleSheet,
        RenderFontCache? fonts,
        PdfExportOptions options,
        Func<WorksheetDescriptor, CellAddress, FormulaValue?>? formulaValueResolver)
    {
        PaperSize paperSize = options.PaperSize ?? model.PageSetup.PaperSize;
        PageOrientation orientation = options.Orientation ?? model.PageSetup.Orientation;
        PdfSize pageSize = PdfSize.FromPaperSize(paperSize, orientation);
        PdfMargins margins = options.Margins ?? model.PageSetup.Margins;

        double printableWidth = Math.Max(36.0, pageSize.Width - margins.Left - margins.Right);
        double printableHeight = Math.Max(36.0, pageSize.Height - margins.Top - margins.Bottom);

        if (model.IsEmpty)
        {
            return new SheetRenderPlan(
                Model: model,
                StyleSheet: styleSheet,
                PageSize: pageSize,
                Margins: margins,
                Scale: 1.0,
                OriginX: margins.Left,
                OriginY: margins.Top,
                VisibleCols: [],
                ColIndexByCol: [],
                ColOffsets: [],
                ColWidths: [],
                RowHeights: [],
                RenderedCells: [],
                Pages: [new PageSlice([], [])]);
        }

        // 1. Collect visible columns and compute cumulative X offsets in unscaled Excel points.
        List<int> visibleCols = [];
        Dictionary<int, int> colIndexByCol = [];
        Dictionary<int, double> colOffsets = [];
        Dictionary<int, double> colWidths = [];
        double totalContentWidth = 0.0;

        for (int c = model.MinCol; c <= model.MaxCol; c++)
        {
            if (model.IsColumnHidden(c))
            {
                continue;
            }

            double w = model.GetColumnWidthPoints(c);
            if (w <= 0.0)
            {
                continue;
            }

            colIndexByCol[c] = visibleCols.Count;
            visibleCols.Add(c);
            colOffsets[c] = totalContentWidth;
            colWidths[c] = w;
            totalContentWidth += w;
        }

        if (visibleCols.Count == 0 || totalContentWidth <= 0.0)
        {
            return new SheetRenderPlan(
                Model: model,
                StyleSheet: styleSheet,
                PageSize: pageSize,
                Margins: margins,
                Scale: 1.0,
                OriginX: margins.Left,
                OriginY: margins.Top,
                VisibleCols: [],
                ColIndexByCol: [],
                ColOffsets: [],
                ColWidths: [],
                RowHeights: [],
                RenderedCells: [],
                Pages: [new PageSlice([], [])]);
        }

        // 2. Collect visible rows and base row heights.
        List<int> visibleRows = [];
        Dictionary<int, double> rowHeights = [];
        for (int r = model.MinRow; r <= model.MaxRow; r++)
        {
            if (model.IsRowHidden(r))
            {
                continue;
            }

            double h = model.GetRowHeightPoints(r);
            if (h <= 0.0)
            {
                continue;
            }

            visibleRows.Add(r);
            rowHeights[r] = h;
        }

        // 3. Resolve formatted cell displays and measure wrapped lines to auto-expand row heights if enabled.
        Dictionary<CellAddress, RenderedCellInfo> renderedCells = [];

        foreach (int r in visibleRows)
        {
            foreach (int c in visibleCols)
            {
                CellAddress addr = new(r, c);
                if (model.IsCoveredNonAnchorCell(addr))
                {
                    continue;
                }

                bool hasMerge = model.TryGetMergeAtTopLeft(addr, out CellRange mergeRange);
                int endRow = hasMerge ? Math.Min(mergeRange.End.Row, model.MaxRow) : r;
                int endCol = hasMerge ? Math.Min(mergeRange.End.Column, model.MaxCol) : c;

                double spanWidth = ComputeSpanWidth(c, endCol, colWidths);
                if (spanWidth <= 0.0)
                {
                    continue;
                }

                int styleIdx = model.GetEffectiveStyleIndex(r, c);
                ExcelCellStyle style = styleSheet.GetStyle(styleIdx);

                model.Cells.TryGetValue(addr, out ParsedCell? parsedCell);
                FormattedCellDisplay display = FormatCellWithFormulaOverride(
                    model.Descriptor,
                    parsedCell,
                    style,
                    options.Culture ?? CultureInfo.InvariantCulture,
                    formulaValueResolver,
                    out FormulaValueKind? evaluatedKind);

                if (string.IsNullOrEmpty(display.Text))
                {
                    continue;
                }

                PdfColor textColor = display.ColorOverride ?? style.Font.Color;
                PdfTextAlignment hAlign = ResolveHorizontalAlignment(style.Alignment.Horizontal, parsedCell, evaluatedKind);
                double indentPt = style.Alignment.Indent * 6.0;
                double fontSize = style.Font.SizePoints;
                double innerWidth = Math.Max(4.0, spanWidth - (2.0 * CellPaddingHorizontalPt) - indentPt);

                bool shouldWrap = style.Alignment.WrapText || display.Text.Contains('\n', StringComparison.Ordinal);
                if (!shouldWrap &&
                    options.WrapOverflowingCells &&
                    !hasMerge &&
                    !style.Alignment.ShrinkToFit &&
                    HasBlockingAdjacentCell(model, visibleCols, colIndexByCol, r, c, hAlign) &&
                    MeasureText(display.Text, fontSize, style.Font, fonts) > innerWidth)
                {
                    shouldWrap = true;
                }

                IReadOnlyList<string> lines;

                if (shouldWrap)
                {
                    lines = WrapText(display.Text, innerWidth, fontSize, style.Font, fonts);
                }
                else
                {
                    if (style.Alignment.ShrinkToFit)
                    {
                        double rawWidth = MeasureText(display.Text, fontSize, style.Font, fonts);
                        if (rawWidth > innerWidth && rawWidth > 0.0)
                        {
                            fontSize = Math.Max(MinShrinkFontSizePt, fontSize * (innerWidth / rawWidth));
                        }
                    }

                    lines = [display.Text];
                }

                renderedCells[addr] = new RenderedCellInfo(
                    Address: addr,
                    EndRow: endRow,
                    EndCol: endCol,
                    Style: style,
                    TextColor: textColor,
                    HorizontalAlignment: hAlign,
                    EffectiveFontSizePt: fontSize,
                    Lines: lines);

                if (options.AutoExpandWrappedRowHeights && shouldWrap && lines.Count > 0)
                {
                    double requiredHeight = (lines.Count * fontSize * LineHeightMultiplier) + (2.0 * CellPaddingVerticalPt);
                    ExpandRowHeightForSpan(r, endRow, requiredHeight, rowHeights);
                }
            }
        }

        // 4. Compute horizontal/vertical scale factor.
        double totalContentHeight = visibleRows.Sum(r => rowHeights[r]);
        double scale = ComputeScaleFactor(
            model.PageSetup,
            options,
            totalContentWidth,
            totalContentHeight,
            printableWidth,
            printableHeight);

        double scaledWidth = totalContentWidth * scale;
        double originX = model.PageSetup.HorizontalCentered && scaledWidth < printableWidth
            ? margins.Left + ((printableWidth - scaledWidth) / 2.0)
            : margins.Left;

        // 5. Paginate visible rows vertically with repeating Print_Titles rows & merge-block integrity.
        List<int> titleRows = ResolveRepeatingTitleRows(model, visibleRows);
        List<PageSlice> pages = PaginateRows(
            model,
            visibleRows,
            rowHeights,
            titleRows,
            printableHeight / scale,
            fitPageBreakSectionsToOnePage: options.FitPageBreakSectionsToOnePage,
            baseScale: scale,
            printableHeight: printableHeight);

        double firstPageHeight = pages.Count == 1
            ? pages[0].AllRows.Sum(r => rowHeights[r]) * (pages[0].ScaleOverride ?? scale)
            : printableHeight;
        double originY = pages.Count == 1 && model.PageSetup.VerticalCentered && firstPageHeight < printableHeight
            ? margins.Top + ((printableHeight - firstPageHeight) / 2.0)
            : margins.Top;

        return new SheetRenderPlan(
            Model: model,
            StyleSheet: styleSheet,
            PageSize: pageSize,
            Margins: margins,
            Scale: scale,
            OriginX: originX,
            OriginY: originY,
            VisibleCols: visibleCols,
            ColIndexByCol: colIndexByCol,
            ColOffsets: colOffsets,
            ColWidths: colWidths,
            RowHeights: rowHeights,
            RenderedCells: renderedCells,
            Pages: pages);
    }

    private static double ComputeScaleFactor(
        ExcelPageSetup setup,
        PdfExportOptions options,
        double contentWidth,
        double contentHeight,
        double printableWidth,
        double printableHeight)
    {
        if (contentWidth <= 0.0)
        {
            return 1.0;
        }

        bool forceFitOneWide = options.FitToPagesWide == true;
        bool disableAutoFit = options.FitToPagesWide == false;

        double scale;
        if (forceFitOneWide)
        {
            scale = Math.Min(1.0, printableWidth / contentWidth);
        }
        else if (setup.FitToPage && !disableAutoFit)
        {
            scale = 1.0;
            if (setup.FitToWidth >= 1)
            {
                scale = Math.Min(scale, (printableWidth * setup.FitToWidth) / contentWidth);
            }

            if (setup.FitToHeight >= 1 && contentHeight > 0.0)
            {
                scale = Math.Min(scale, (printableHeight * setup.FitToHeight) / contentHeight);
            }
        }
        else
        {
            scale = setup.ScalePercent / 100.0;
            if (!disableAutoFit && contentWidth * scale > printableWidth)
            {
                scale = printableWidth / contentWidth;
            }
        }

        return Math.Clamp(scale, 0.1, 4.0);
    }

    private static List<int> ResolveRepeatingTitleRows(ExcelWorksheetModel model, List<int> visibleRows)
    {
        if (!model.PageSetup.PrintTitleStartRow.HasValue || !model.PageSetup.PrintTitleEndRow.HasValue)
        {
            return [];
        }

        int start = model.PageSetup.PrintTitleStartRow.Value;
        int end = model.PageSetup.PrintTitleEndRow.Value;
        return visibleRows.Where(r => r >= start && r <= end).ToList();
    }

    private static List<PageSlice> PaginateRows(
        ExcelWorksheetModel model,
        List<int> visibleRows,
        Dictionary<int, double> rowHeights,
        List<int> titleRows,
        double maxPageHeightUnscaled,
        bool fitPageBreakSectionsToOnePage,
        double baseScale,
        double printableHeight)
    {
        if (visibleRows.Count == 0)
        {
            return [new PageSlice([], [])];
        }

        if (fitPageBreakSectionsToOnePage && model.HorizontalPageBreaks.Count > 0)
        {
            return PaginateManualSectionsFitToOnePage(model, visibleRows, rowHeights, titleRows, baseScale, printableHeight);
        }

        // Map each row to the maximum end-row of any vertical merge starting at or spanning through it,
        // so vertically merged blocks stay intact whenever they fit on a single page.
        Dictionary<int, int> mergeEndByStartRow = [];
        foreach (CellRange merge in model.MergedRanges)
        {
            if (merge.End.Row > merge.Start.Row)
            {
                int start = merge.Start.Row;
                if (!mergeEndByStartRow.TryGetValue(start, out int existingEnd) || merge.End.Row > existingEnd)
                {
                    mergeEndByStartRow[start] = merge.End.Row;
                }
            }
        }

        double titleHeight = titleRows.Sum(r => rowHeights[r]);
        int lastTitleRow = titleRows.Count > 0 ? titleRows[^1] : 0;

        List<PageSlice> pages = [];
        List<int> currentRepeated = [];
        List<int> currentBody = [];
        double currentHeight = 0.0;
        const double epsilon = 0.05;

        int i = 0;
        while (i < visibleRows.Count)
        {
            // Group a contiguous vertical-merge block if it fits on a single page.
            int blockStartIdx = i;
            int blockMaxRow = visibleRows[i];
            int blockEndIdx = i;

            for (int probe = i; probe < visibleRows.Count; probe++)
            {
                int r = visibleRows[probe];
                if (r > blockMaxRow)
                {
                    break;
                }

                blockEndIdx = probe;
                if (mergeEndByStartRow.TryGetValue(r, out int mEnd) && mEnd > blockMaxRow)
                {
                    blockMaxRow = mEnd;
                }
            }

            double blockHeight = 0.0;
            for (int k = blockStartIdx; k <= blockEndIdx; k++)
            {
                blockHeight += rowHeights[visibleRows[k]];
            }

            // If a huge vertical merge itself is taller than a whole page, fall back to splitting row-by-row.
            bool keepBlockTogether = blockHeight <= maxPageHeightUnscaled + epsilon;
            int stepEndIdx = keepBlockTogether ? blockEndIdx : blockStartIdx;
            double stepHeight = keepBlockTogether ? blockHeight : rowHeights[visibleRows[blockStartIdx]];

            bool manualPageBreak = currentBody.Count > 0 &&
                model.HasHorizontalPageBreakBetween(currentBody[^1], visibleRows[blockStartIdx]);

            if (currentBody.Count > 0 && (manualPageBreak || currentHeight + stepHeight > maxPageHeightUnscaled + epsilon))
            {
                pages.Add(new PageSlice(currentRepeated, currentBody));
                currentBody = [];

                // Prepend repeating Print_Titles rows on continuation pages once we have passed the title rows.
                bool applyTitles = titleRows.Count > 0 &&
                                   visibleRows[blockStartIdx] > lastTitleRow &&
                                   titleHeight < maxPageHeightUnscaled * 0.6;
                currentRepeated = applyTitles ? [.. titleRows] : [];
                currentHeight = applyTitles ? titleHeight : 0.0;
            }

            for (int k = blockStartIdx; k <= stepEndIdx; k++)
            {
                currentBody.Add(visibleRows[k]);
            }

            currentHeight += stepHeight;
            i = stepEndIdx + 1;
        }

        if (currentBody.Count > 0 || pages.Count == 0)
        {
            pages.Add(new PageSlice(currentRepeated, currentBody));
        }

        return pages;
    }

    private static List<PageSlice> PaginateManualSectionsFitToOnePage(
        ExcelWorksheetModel model,
        List<int> visibleRows,
        Dictionary<int, double> rowHeights,
        List<int> titleRows,
        double baseScale,
        double printableHeight)
    {
        List<PageSlice> pages = [];
        List<int> currentBody = [];
        double titleHeight = titleRows.Sum(r => rowHeights[r]);
        int lastTitleRow = titleRows.Count > 0 ? titleRows[^1] : 0;
        const double epsilon = 0.05;

        void FlushSection()
        {
            if (currentBody.Count == 0)
            {
                return;
            }

            bool applyTitles = pages.Count > 0 &&
                               titleRows.Count > 0 &&
                               currentBody[0] > lastTitleRow &&
                               titleHeight < (printableHeight / Math.Max(0.1, baseScale)) * 0.6;
            List<int> repeated = applyTitles ? [.. titleRows] : [];
            double sectionHeight = (applyTitles ? titleHeight : 0.0) + currentBody.Sum(r => rowHeights[r]);

            double? scaleOverride = null;
            if (sectionHeight > 0.0 && (sectionHeight * baseScale) > printableHeight + epsilon)
            {
                scaleOverride = Math.Clamp(printableHeight / sectionHeight, 0.1, baseScale);
            }

            pages.Add(new PageSlice(repeated, currentBody, scaleOverride));
            currentBody = [];
        }

        for (int i = 0; i < visibleRows.Count; i++)
        {
            int row = visibleRows[i];
            if (currentBody.Count > 0 && model.HasHorizontalPageBreakBetween(currentBody[^1], row))
            {
                FlushSection();
            }

            currentBody.Add(row);
        }

        FlushSection();
        if (pages.Count == 0)
        {
            pages.Add(new PageSlice([], []));
        }

        return pages;
    }

    private static void DrawPage(
        PdfPageCanvas canvas,
        SheetRenderPlan plan,
        PageSlice slice,
        int pageNumber,
        int totalPages,
        bool isFirstPageOfSheet,
        RenderFontCache? fonts,
        PdfExportOptions options)
    {
        SheetRenderPlan effectivePlan = plan;
        if (slice.ScaleOverride.HasValue && Math.Abs(slice.ScaleOverride.Value - plan.Scale) > 0.0001)
        {
            double overrideScale = slice.ScaleOverride.Value;
            double printableWidth = Math.Max(36.0, plan.PageSize.Width - plan.Margins.Left - plan.Margins.Right);
            double totalContentWidth = plan.VisibleCols.Count > 0
                ? plan.ColOffsets[plan.VisibleCols[^1]] + plan.ColWidths[plan.VisibleCols[^1]]
                : 0.0;
            double scaledW = totalContentWidth * overrideScale;
            double newOriginX = plan.Model.PageSetup.HorizontalCentered && scaledW < printableWidth
                ? plan.Margins.Left + ((printableWidth - scaledW) / 2.0)
                : plan.Margins.Left;
            effectivePlan = plan with { Scale = overrideScale, OriginX = newOriginX };
        }

        List<int> pageRows = slice.AllRows;
        if (pageRows.Count > 0 && effectivePlan.VisibleCols.Count > 0)
        {
            // Compute vertical Y offset on this page for every row entry (handling repeated title rows cleanly).
            List<(int Row, double TopY, double Height)> rowSlots = new(pageRows.Count);
            Dictionary<int, (double TopY, double Height)> rowSlotMap = [];
            double cursorY = effectivePlan.OriginY;

            foreach (int r in pageRows)
            {
                double h = effectivePlan.RowHeights[r] * effectivePlan.Scale;
                rowSlots.Add((r, cursorY, h));
                rowSlotMap[r] = (cursorY, h);
                cursorY += h;
            }

            // Layer 1: Cell background fills
            DrawBackgroundFills(canvas, effectivePlan, rowSlots, rowSlotMap);

            // Layer 2: Optional light gridlines
            if (options.ShowGridLines || effectivePlan.Model.PageSetup.PrintGridLines)
            {
                DrawGridLines(canvas, effectivePlan, rowSlots);
            }

            // Layer 3: Cell and merged-range borders
            DrawBorders(canvas, effectivePlan, rowSlots, rowSlotMap);

            // Layer 4: Cell text (clipped, aligned, wrapped, underlined/strikethrough)
            DrawCellTexts(canvas, effectivePlan, rowSlots, rowSlotMap, fonts);

            // Layer 5: Embedded drawing images anchored to rows rendered on this page (including repeating Print_Titles)
            DrawImages(canvas, effectivePlan, rowSlotMap);
        }

        // Layer 6: Page header and footer
        DrawHeaderAndFooter(canvas, effectivePlan, pageNumber, totalPages, isFirstPageOfSheet, fonts, options);
    }

    private static void DrawBackgroundFills(
        PdfPageCanvas canvas,
        SheetRenderPlan plan,
        List<(int Row, double TopY, double Height)> rowSlots,
        Dictionary<int, (double TopY, double Height)> rowSlotMap)
    {
        HashSet<CellAddress> drawnMerges = [];

        foreach ((int r, double topY, double rowH) in rowSlots)
        {
            foreach (int c in plan.VisibleCols)
            {
                CellAddress addr = new(r, c);
                if (plan.Model.TryGetMergeAnchor(addr, out CellAddress anchor))
                {
                    if (!rowSlotMap.ContainsKey(anchor.Row) && !drawnMerges.Contains(anchor))
                    {
                        // Continuation of a multi-page split merge: paint this row slice with anchor's fill.
                        int anchorStyleIdx = plan.Model.GetEffectiveStyleIndex(anchor.Row, anchor.Column);
                        PdfColor? anchorFill = plan.StyleSheet.GetStyle(anchorStyleIdx).FillColor;
                        if (anchorFill.HasValue)
                        {
                            double x = plan.OriginX + (plan.ColOffsets[c] * plan.Scale);
                            double w = plan.ColWidths[c] * plan.Scale;
                            canvas.FillRectangle(x, topY, w, rowH, anchorFill.Value);
                        }
                    }

                    continue;
                }

                int styleIdx = plan.Model.GetEffectiveStyleIndex(r, c);
                PdfColor? fill = plan.StyleSheet.GetStyle(styleIdx).FillColor;
                if (!fill.HasValue)
                {
                    continue;
                }

                if (plan.Model.TryGetMergeAtTopLeft(addr, out CellRange merge))
                {
                    drawnMerges.Add(addr);
                    (double x, double y, double w, double h) = ComputeRectOnPage(plan, merge, topY, rowSlotMap);
                    if (w > 0.0 && h > 0.0)
                    {
                        canvas.FillRectangle(x, y, w, h, fill.Value);
                    }
                }
                else
                {
                    double x = plan.OriginX + (plan.ColOffsets[c] * plan.Scale);
                    double w = plan.ColWidths[c] * plan.Scale;
                    canvas.FillRectangle(x, topY, w, rowH, fill.Value);
                }
            }
        }
    }

    private static void DrawGridLines(
        PdfPageCanvas canvas,
        SheetRenderPlan plan,
        List<(int Row, double TopY, double Height)> rowSlots)
    {
        double lineW = Math.Max(0.25, 0.35 * plan.Scale);

        foreach ((int r, double topY, double rowH) in rowSlots)
        {
            foreach (int c in plan.VisibleCols)
            {
                CellAddress addr = new(r, c);
                CellRange? merge = null;
                if (plan.Model.TryGetMergeAtTopLeft(addr, out CellRange ownMerge))
                {
                    merge = ownMerge;
                }
                else if (plan.Model.TryGetMergeAnchor(addr, out CellAddress anchor) &&
                         plan.Model.TryGetMergeAtTopLeft(anchor, out CellRange parentMerge))
                {
                    merge = parentMerge;
                }

                double x = plan.OriginX + (plan.ColOffsets[c] * plan.Scale);
                double w = plan.ColWidths[c] * plan.Scale;

                if (merge is null || r == merge.Value.Start.Row)
                {
                    canvas.DrawLine(x, topY, x + w, topY, GridLineColor, lineW);
                }

                if (merge is null || r == merge.Value.End.Row)
                {
                    canvas.DrawLine(x, topY + rowH, x + w, topY + rowH, GridLineColor, lineW);
                }

                if (merge is null || c == merge.Value.Start.Column)
                {
                    canvas.DrawLine(x, topY, x, topY + rowH, GridLineColor, lineW);
                }

                if (merge is null || c == merge.Value.End.Column)
                {
                    canvas.DrawLine(x + w, topY, x + w, topY + rowH, GridLineColor, lineW);
                }
            }
        }
    }

    private static void DrawBorders(
        PdfPageCanvas canvas,
        SheetRenderPlan plan,
        List<(int Row, double TopY, double Height)> rowSlots,
        Dictionary<int, (double TopY, double Height)> rowSlotMap)
    {
        foreach ((int r, double topY, double rowH) in rowSlots)
        {
            foreach (int c in plan.VisibleCols)
            {
                CellAddress addr = new(r, c);
                CellRange? merge = null;
                if (plan.Model.TryGetMergeAtTopLeft(addr, out CellRange ownMerge))
                {
                    merge = ownMerge;
                }
                else if (plan.Model.TryGetMergeAnchor(addr, out CellAddress anchor) &&
                         plan.Model.TryGetMergeAtTopLeft(anchor, out CellRange parentMerge))
                {
                    merge = parentMerge;
                }

                int styleIdx = plan.Model.GetEffectiveStyleIndex(r, c);
                ExcelBorder border = plan.StyleSheet.GetStyle(styleIdx).Border;

                // Third-party writers (EPPlus, ClosedXML, openpyxl) often write borders only on the merge anchor cell
                // without emitting trailing <c> elements for covered cells. Fall back to anchor's border on outer edges.
                if (!border.HasAnyBorder &&
                    merge is not null &&
                    !plan.Model.Cells.ContainsKey(addr))
                {
                    int anchorStyleIdx = plan.Model.GetEffectiveStyleIndex(merge.Value.Start.Row, merge.Value.Start.Column);
                    border = plan.StyleSheet.GetStyle(anchorStyleIdx).Border;
                }

                if (!border.HasAnyBorder)
                {
                    continue;
                }

                double x = plan.OriginX + (plan.ColOffsets[c] * plan.Scale);
                double w = plan.ColWidths[c] * plan.Scale;

                // Only draw outer perimeter edges of a merged cell; suppress interior borders inside merges.
                bool drawTop = merge is null || r == merge.Value.Start.Row || !rowSlotMap.ContainsKey(r - 1);
                bool drawBottom = merge is null || r == merge.Value.End.Row || !rowSlotMap.ContainsKey(r + 1);
                bool drawLeft = merge is null || c == merge.Value.Start.Column;
                bool drawRight = merge is null || c == merge.Value.End.Column;

                if (drawTop && border.Top.HasLine)
                {
                    DrawBorderSegment(canvas, x, topY, x + w, topY, border.Top, plan.Scale, isHorizontal: true);
                }

                if (drawBottom && border.Bottom.HasLine)
                {
                    DrawBorderSegment(canvas, x, topY + rowH, x + w, topY + rowH, border.Bottom, plan.Scale, isHorizontal: true);
                }

                if (drawLeft && border.Left.HasLine)
                {
                    DrawBorderSegment(canvas, x, topY, x, topY + rowH, border.Left, plan.Scale, isHorizontal: false);
                }

                if (drawRight && border.Right.HasLine)
                {
                    DrawBorderSegment(canvas, x + w, topY, x + w, topY + rowH, border.Right, plan.Scale, isHorizontal: false);
                }
            }
        }
    }

    private static void DrawBorderSegment(
        PdfPageCanvas canvas,
        double x1,
        double y1,
        double x2,
        double y2,
        ExcelBorderSide side,
        double scale,
        bool isHorizontal)
    {
        double lineWidth = Math.Max(0.25, side.GetLineWidthPoints() * scale);

        if (side.IsDouble)
        {
            double offset = Math.Max(0.75, 1.1 * scale);
            double thinWidth = Math.Max(0.25, 0.4 * scale);
            if (isHorizontal)
            {
                canvas.DrawLine(x1, y1 - offset, x2, y2 - offset, side.Color, thinWidth, PdfLineStyle.Solid);
                canvas.DrawLine(x1, y1 + offset, x2, y2 + offset, side.Color, thinWidth, PdfLineStyle.Solid);
            }
            else
            {
                canvas.DrawLine(x1 - offset, y1, x2 - offset, y2, side.Color, thinWidth, PdfLineStyle.Solid);
                canvas.DrawLine(x1 + offset, y1, x2 + offset, y2, side.Color, thinWidth, PdfLineStyle.Solid);
            }

            return;
        }

        canvas.DrawLine(x1, y1, x2, y2, side.Color, lineWidth, side.GetPdfLineStyle());
    }

    private static void DrawCellTexts(
        PdfPageCanvas canvas,
        SheetRenderPlan plan,
        List<(int Row, double TopY, double Height)> rowSlots,
        Dictionary<int, (double TopY, double Height)> rowSlotMap,
        RenderFontCache? fonts)
    {
        foreach ((int r, double topY, double rowH) in rowSlots)
        {
            foreach (int c in plan.VisibleCols)
            {
                CellAddress addr = new(r, c);
                if (!plan.RenderedCells.TryGetValue(addr, out RenderedCellInfo? cellInfo))
                {
                    continue;
                }

                double x;
                double y;
                double w;
                double h;

                bool isMerged = plan.Model.TryGetMergeAtTopLeft(addr, out CellRange merge);
                if (isMerged)
                {
                    (x, y, w, h) = ComputeRectOnPage(plan, merge, topY, rowSlotMap);
                }
                else
                {
                    x = plan.OriginX + (plan.ColOffsets[c] * plan.Scale);
                    y = topY;
                    w = plan.ColWidths[c] * plan.Scale;
                    h = rowH;
                }

                if (w <= 0.5 || h <= 0.5)
                {
                    continue;
                }

                double scaledFontSize = Math.Max(2.0, cellInfo.EffectiveFontSizePt * plan.Scale);
                double padH = CellPaddingHorizontalPt * plan.Scale;
                double padV = CellPaddingVerticalPt * plan.Scale;
                double indent = cellInfo.Style.Alignment.Indent * 6.0 * plan.Scale;

                // Match Excel's unwrapped single-line overflow into contiguous empty adjacent cells.
                double clipX = x;
                double clipW = w;
                if (!isMerged &&
                    !cellInfo.Style.Alignment.WrapText &&
                    !cellInfo.Style.Alignment.ShrinkToFit &&
                    cellInfo.Lines.Count == 1)
                {
                    (clipX, clipW) = ComputeUnwrappedOverflowBox(plan, r, c, x, w, cellInfo.HorizontalAlignment);
                }

                double textBoxX = x + padH + (cellInfo.HorizontalAlignment == PdfTextAlignment.Left ? indent : 0.0);
                double textBoxW = Math.Max(1.0, w - (2.0 * padH) - indent);
                double lineH = scaledFontSize * LineHeightMultiplier;
                double blockH = cellInfo.Lines.Count * lineH;

                double startY = cellInfo.Style.Alignment.Vertical switch
                {
                    ExcelVerticalAlignment.Top => y + padV,
                    ExcelVerticalAlignment.Center => y + Math.Max(padV, (h - blockH) / 2.0),
                    _ => y + Math.Max(padV, h - padV - blockH)
                };

                double ascentOffset = scaledFontSize * 0.80;
                double clipInset = Math.Min(1.0 * plan.Scale, clipW * 0.1);

                canvas.SaveState();
                try
                {
                    canvas.ClipRectangle(clipX + clipInset, y, Math.Max(0.5, clipW - (2.0 * clipInset)), h);
                    for (int li = 0; li < cellInfo.Lines.Count; li++)
                    {
                        string line = cellInfo.Lines[li];
                        if (line.Length == 0)
                        {
                            continue;
                        }

                        double baselineY = startY + (li * lineH) + ascentOffset;
                        DrawStyledLine(
                            canvas,
                            line,
                            textBoxX,
                            baselineY,
                            textBoxW,
                            scaledFontSize,
                            cellInfo.HorizontalAlignment,
                            cellInfo.Style.Font,
                            cellInfo.TextColor,
                            fonts);
                    }
                }
                finally
                {
                    canvas.RestoreState();
                }
            }
        }
    }

    private static (double ClipX, double ClipW) ComputeUnwrappedOverflowBox(
        SheetRenderPlan plan,
        int row,
        int col,
        double cellX,
        double cellW,
        PdfTextAlignment alignment)
    {
        if (!plan.ColIndexByCol.TryGetValue(col, out int colIdx))
        {
            return (cellX, cellW);
        }

        double extraLeft = 0.0;
        if (alignment is PdfTextAlignment.Right or PdfTextAlignment.Center)
        {
            for (int i = colIdx - 1; i >= 0; i--)
            {
                int prevCol = plan.VisibleCols[i];
                if (!IsCellEmptyForOverflow(plan, row, prevCol))
                {
                    break;
                }

                extraLeft += plan.ColWidths[prevCol] * plan.Scale;
            }
        }

        double extraRight = 0.0;
        if (alignment is PdfTextAlignment.Left or PdfTextAlignment.Center)
        {
            for (int i = colIdx + 1; i < plan.VisibleCols.Count; i++)
            {
                int nextCol = plan.VisibleCols[i];
                if (!IsCellEmptyForOverflow(plan, row, nextCol))
                {
                    break;
                }

                extraRight += plan.ColWidths[nextCol] * plan.Scale;
            }
        }

        if (alignment == PdfTextAlignment.Center)
        {
            double sym = Math.Min(extraLeft, extraRight);
            return (cellX - sym, cellW + (2.0 * sym));
        }

        return (cellX - extraLeft, cellW + extraLeft + extraRight);
    }

    private static bool IsCellEmptyForOverflow(SheetRenderPlan plan, int row, int col)
    {
        CellAddress addr = new(row, col);
        if (plan.RenderedCells.ContainsKey(addr))
        {
            return false;
        }

        if (plan.Model.TryGetMergeAnchor(addr, out CellAddress anchor) && plan.RenderedCells.ContainsKey(anchor))
        {
            return false;
        }

        return true;
    }

    private static bool HasBlockingAdjacentCell(
        ExcelWorksheetModel model,
        List<int> visibleCols,
        Dictionary<int, int> colIndexByCol,
        int row,
        int col,
        PdfTextAlignment alignment)
    {
        if (!colIndexByCol.TryGetValue(col, out int colIdx))
        {
            return false;
        }

        bool rightBlocked = colIdx + 1 >= visibleCols.Count || IsModelCellPopulated(model, row, visibleCols[colIdx + 1]);
        bool leftBlocked = colIdx - 1 < 0 || IsModelCellPopulated(model, row, visibleCols[colIdx - 1]);

        return alignment switch
        {
            PdfTextAlignment.Left => rightBlocked,
            PdfTextAlignment.Right => leftBlocked,
            PdfTextAlignment.Center => leftBlocked || rightBlocked,
            _ => rightBlocked
        };
    }

    private static bool IsModelCellPopulated(ExcelWorksheetModel model, int row, int col)
    {
        CellAddress addr = new(row, col);
        if (model.Cells.TryGetValue(addr, out ParsedCell? cell) &&
            (cell.Kind != OpenXmlCellKind.Empty || !string.IsNullOrWhiteSpace(cell.Formula)))
        {
            return true;
        }

        if (model.TryGetMergeAnchor(addr, out CellAddress anchor) &&
            model.Cells.TryGetValue(anchor, out ParsedCell? anchorCell) &&
            (anchorCell.Kind != OpenXmlCellKind.Empty || !string.IsNullOrWhiteSpace(anchorCell.Formula)))
        {
            return true;
        }

        return false;
    }

    private static void DrawImages(
        PdfPageCanvas canvas,
        SheetRenderPlan plan,
        Dictionary<int, (double TopY, double Height)> rowSlotMap)
    {
        if (plan.Model.Images.Count == 0)
        {
            return;
        }

        foreach (ExcelDrawingImage img in plan.Model.Images)
        {
            // Draw images on any page rendering their anchor row (allows letterhead logos inside Print_Titles to repeat).
            if (!rowSlotMap.TryGetValue(img.FromRow, out (double TopY, double Height) fromSlot))
            {
                continue;
            }

            if (!plan.ColOffsets.TryGetValue(img.FromCol, out double fromColOffset))
            {
                continue;
            }

            double drawX = plan.OriginX + ((fromColOffset + img.FromColOffsetPt) * plan.Scale);
            double drawY = fromSlot.TopY + (img.FromRowOffsetPt * plan.Scale);
            double drawW;
            double drawH;

            if (img.IsOneCellSizing && img.ExplicitWidthPt.HasValue && img.ExplicitHeightPt.HasValue)
            {
                drawW = img.ExplicitWidthPt.Value * plan.Scale;
                drawH = img.ExplicitHeightPt.Value * plan.Scale;
            }
            else if (img.ToCol.HasValue && img.ToRow.HasValue &&
                     TryResolveColumnOffset(plan, img.ToCol.Value, out double toColOffset) &&
                     rowSlotMap.TryGetValue(img.ToRow.Value, out (double TopY, double Height) toSlot))
            {
                double endX = plan.OriginX + ((toColOffset + (img.ToColOffsetPt ?? 0.0)) * plan.Scale);
                double endY = toSlot.TopY + ((img.ToRowOffsetPt ?? 0.0) * plan.Scale);
                drawW = Math.Max(1.0, endX - drawX);
                drawH = Math.Max(1.0, endY - drawY);
            }
            else if (img.ExplicitWidthPt.HasValue && img.ExplicitHeightPt.HasValue)
            {
                drawW = img.ExplicitWidthPt.Value * plan.Scale;
                drawH = img.ExplicitHeightPt.Value * plan.Scale;
            }
            else
            {
                drawW = img.Image.PixelWidth * 0.75 * plan.Scale;
                drawH = img.Image.PixelHeight * 0.75 * plan.Scale;
            }

            if (drawW > 0.5 && drawH > 0.5)
            {
                canvas.DrawImage(img.Image, drawX, drawY, drawW, drawH);
            }
        }
    }

    private static bool TryResolveColumnOffset(SheetRenderPlan plan, int col, out double offset)
    {
        if (plan.ColOffsets.TryGetValue(col, out offset))
        {
            return true;
        }

        if (plan.VisibleCols.Count > 0 && col > plan.VisibleCols[^1])
        {
            int lastCol = plan.VisibleCols[^1];
            offset = plan.ColOffsets[lastCol] + plan.ColWidths[lastCol];
            return true;
        }

        offset = 0.0;
        return false;
    }

    private static void DrawHeaderAndFooter(
        PdfPageCanvas canvas,
        SheetRenderPlan plan,
        int pageNumber,
        int totalPages,
        bool isFirstPageOfSheet,
        RenderFontCache? fonts,
        PdfExportOptions options)
    {
        const double hfFontSize = 8.5;
        PdfColor hfColor = PdfColor.DarkGray;
        double leftX = plan.Margins.Left;
        double usableWidth = Math.Max(36.0, plan.PageSize.Width - plan.Margins.Left - plan.Margins.Right);

        ExcelFontStyle hfFont = plan.StyleSheet.DefaultFont with
        {
            SizePoints = hfFontSize,
            Bold = false,
            Italic = false,
            Underline = false,
            Strikethrough = false,
            Color = hfColor
        };

        string? activeHeader = plan.Model.PageSetup.DifferentFirstPage && isFirstPageOfSheet
            ? plan.Model.PageSetup.FirstHeader
            : plan.Model.PageSetup.OddHeader;

        if (!string.IsNullOrWhiteSpace(activeHeader))
        {
            double headerBaselineY = Math.Max(14.0, plan.Model.PageSetup.HeaderMarginPt + hfFontSize);
            DrawExcelHeaderFooterSections(
                canvas,
                activeHeader,
                leftX,
                headerBaselineY,
                usableWidth,
                hfFontSize,
                hfFont,
                hfColor,
                pageNumber,
                totalPages,
                plan.Model.Descriptor.Name,
                fonts);
        }

        double footerBaselineY = Math.Min(
            plan.PageSize.Height - 10.0,
            plan.PageSize.Height - Math.Max(12.0, plan.Model.PageSetup.FooterMarginPt));

        string? activeFooter = plan.Model.PageSetup.DifferentFirstPage && isFirstPageOfSheet
            ? plan.Model.PageSetup.FirstFooter
            : plan.Model.PageSetup.OddFooter;

        if (!string.IsNullOrWhiteSpace(options.FooterTemplate))
        {
            string rendered = options.FooterTemplate
                .Replace("{Page}", pageNumber.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal)
                .Replace("{TotalPages}", totalPages.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal)
                .Replace("{SheetName}", plan.Model.Descriptor.Name, StringComparison.Ordinal);

            DrawMultiLineHeaderFooter(
                canvas,
                rendered,
                leftX,
                footerBaselineY,
                usableWidth,
                hfFontSize,
                PdfTextAlignment.Center,
                hfFont,
                hfColor,
                fonts);
        }
        else if (!string.IsNullOrWhiteSpace(activeFooter))
        {
            DrawExcelHeaderFooterSections(
                canvas,
                activeFooter,
                leftX,
                footerBaselineY,
                usableWidth,
                hfFontSize,
                hfFont,
                hfColor,
                pageNumber,
                totalPages,
                plan.Model.Descriptor.Name,
                fonts);
        }
    }

    private static void DrawExcelHeaderFooterSections(
        PdfPageCanvas canvas,
        string rawHeaderFooter,
        double x,
        double baselineY,
        double usableWidth,
        double fontSize,
        ExcelFontStyle font,
        PdfColor color,
        int pageNumber,
        int totalPages,
        string sheetName,
        RenderFontCache? fonts)
    {
        (string left, string center, string right) = ParseExcelHeaderFooter(
            rawHeaderFooter,
            pageNumber,
            totalPages,
            sheetName);

        if (left.Length > 0)
        {
            DrawMultiLineHeaderFooter(canvas, left, x, baselineY, usableWidth, fontSize, PdfTextAlignment.Left, font, color, fonts);
        }

        if (center.Length > 0)
        {
            DrawMultiLineHeaderFooter(canvas, center, x, baselineY, usableWidth, fontSize, PdfTextAlignment.Center, font, color, fonts);
        }

        if (right.Length > 0)
        {
            DrawMultiLineHeaderFooter(canvas, right, x, baselineY, usableWidth, fontSize, PdfTextAlignment.Right, font, color, fonts);
        }
    }

    private static void DrawMultiLineHeaderFooter(
        PdfPageCanvas canvas,
        string text,
        double x,
        double baselineY,
        double usableWidth,
        double fontSize,
        PdfTextAlignment alignment,
        ExcelFontStyle font,
        PdfColor color,
        RenderFontCache? fonts)
    {
        string normalized = text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
        string[] lines = normalized.Split('\n');
        double step = fontSize * 1.15;

        for (int i = 0; i < lines.Length; i++)
        {
            string line = lines[i].Trim();
            if (line.Length == 0)
            {
                continue;
            }

            DrawStyledLine(canvas, line, x, baselineY + (i * step), usableWidth, fontSize, alignment, font, color, fonts);
        }
    }

    internal static (string Left, string Center, string Right) ParseExcelHeaderFooter(
        string raw,
        int pageNumber,
        int totalPages,
        string sheetName)
    {
        StringBuilder left = new();
        StringBuilder center = new();
        StringBuilder right = new();
        StringBuilder current = center; // Default Excel section when no &L/&C/&R prefix is given

        for (int i = 0; i < raw.Length; i++)
        {
            char ch = raw[i];
            if (ch != '&' || i + 1 >= raw.Length)
            {
                current.Append(ch);
                continue;
            }

            char code = raw[++i];
            switch (code)
            {
                case '&':
                    current.Append('&');
                    break;
                case 'L':
                case 'l':
                    current = left;
                    break;
                case 'C':
                case 'c':
                    current = center;
                    break;
                case 'R':
                case 'r':
                    current = right;
                    break;
                case 'P':
                case 'p':
                    current.Append(pageNumber.ToString(CultureInfo.InvariantCulture));
                    break;
                case 'N':
                case 'n':
                    current.Append(totalPages.ToString(CultureInfo.InvariantCulture));
                    break;
                case 'A':
                case 'a':
                    current.Append(sheetName);
                    break;
                case 'D':
                case 'd':
                    current.Append(DateTime.Today.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
                    break;
                case 'T':
                case 't':
                    current.Append(DateTime.Now.ToString("HH:mm", CultureInfo.InvariantCulture));
                    break;
                case '"':
                    // Skip font name directive &"Arial,Bold"
                    int closeQuote = raw.IndexOf('"', i + 1);
                    if (closeQuote > i)
                    {
                        i = closeQuote;
                    }

                    break;
                case 'K':
                case 'k':
                    // Skip 6-char hex color code &KRRGGBB
                    i = Math.Min(raw.Length - 1, i + 6);
                    break;
                default:
                    if (char.IsDigit(code))
                    {
                        // Skip font size directive &10
                        while (i + 1 < raw.Length && char.IsDigit(raw[i + 1]))
                        {
                            i++;
                        }
                    }

                    // Other style toggles (&B, &I, &U, &S, &E, &X, &Y) are ignored for header/footer text.
                    break;
            }
        }

        return (left.ToString().Trim(), center.ToString().Trim(), right.ToString().Trim());
    }

    private static void DrawStyledLine(
        PdfPageCanvas canvas,
        string text,
        double x,
        double baselineY,
        double maxWidth,
        double fontSize,
        PdfTextAlignment alignment,
        ExcelFontStyle fontStyle,
        PdfColor color,
        RenderFontCache? fonts)
    {
        bool needsWidth = alignment != PdfTextAlignment.Left || fontStyle.Underline || fontStyle.Strikethrough;
        double textWidth = 0.0;
        double drawX;

        if (fonts is not null)
        {
            IReadOnlyList<PdfFont> chain = fonts.Resolve(fontStyle);
            if (needsWidth)
            {
                textWidth = fonts.MeasureWidth(text, fontSize, fontStyle, chain);
            }

            drawX = alignment switch
            {
                PdfTextAlignment.Center => x + ((maxWidth - textWidth) / 2.0),
                PdfTextAlignment.Right => x + maxWidth - textWidth,
                _ => x
            };
            canvas.DrawText(text, drawX, baselineY, fontSize, chain, color);
        }
        else
        {
            PdfStandardFont stdFont = ResolveStandardFont(fontStyle);
            if (needsWidth)
            {
                textWidth = PdfPageCanvas.MeasureTextWidth(text, fontSize, stdFont);
            }

            drawX = alignment switch
            {
                PdfTextAlignment.Center => x + ((maxWidth - textWidth) / 2.0),
                PdfTextAlignment.Right => x + maxWidth - textWidth,
                _ => x
            };
            canvas.DrawText(text, drawX, baselineY, fontSize, stdFont, color);
        }

        if (!fontStyle.Underline && !fontStyle.Strikethrough)
        {
            return;
        }

        double lineThickness = Math.Max(0.35, fontSize * 0.055);

        if (fontStyle.Underline)
        {
            double underlineY = baselineY + (fontSize * 0.14);
            canvas.DrawLine(drawX, underlineY, drawX + textWidth, underlineY, color, lineThickness);
        }

        if (fontStyle.Strikethrough)
        {
            double strikeY = baselineY - (fontSize * 0.28);
            canvas.DrawLine(drawX, strikeY, drawX + textWidth, strikeY, color, lineThickness);
        }
    }

    private static IReadOnlyList<string> WrapText(
        string text,
        double maxWidth,
        double fontSize,
        ExcelFontStyle fontStyle,
        RenderFontCache? fonts)
    {
        if (fonts is not null)
        {
            return fonts.Wrap(text, maxWidth, fontSize, fontStyle);
        }

        return PdfTextWrapper.Wrap(text, maxWidth, fontSize, ResolveStandardFont(fontStyle));
    }

    private static double MeasureText(
        string text,
        double fontSize,
        ExcelFontStyle fontStyle,
        RenderFontCache? fonts)
    {
        if (fonts is not null)
        {
            return fonts.MeasureWidth(text, fontSize, fontStyle, fonts.Resolve(fontStyle));
        }

        return PdfPageCanvas.MeasureTextWidth(text, fontSize, ResolveStandardFont(fontStyle));
    }

    private sealed class RenderFontCache(FontRegistry registry)
    {
        private const int MaxCacheEntries = 16_384;
        private readonly Dictionary<FontCacheKey, IReadOnlyList<PdfFont>> _chains = [];
        private readonly Dictionary<MeasureCacheKey, double> _measureCache = [];
        private readonly Dictionary<WrapCacheKey, IReadOnlyList<string>> _wrapCache = [];

        public IReadOnlyList<PdfFont> Resolve(ExcelFontStyle style)
        {
            FontCacheKey key = new(style.Name ?? string.Empty, style.Bold, style.Italic);
            if (!_chains.TryGetValue(key, out IReadOnlyList<PdfFont>? chain))
            {
                chain = registry.ResolveChain(style.Name, style.Bold, style.Italic);
                _chains[key] = chain;
            }

            return chain;
        }

        public double MeasureWidth(string text, double fontSize, ExcelFontStyle style, IReadOnlyList<PdfFont> chain)
        {
            if (text.Length == 0)
            {
                return 0.0;
            }

            int sizeKey = (int)Math.Round(fontSize * 100.0);
            MeasureCacheKey key = new(text, new FontCacheKey(style.Name ?? string.Empty, style.Bold, style.Italic), sizeKey);
            if (_measureCache.TryGetValue(key, out double cached))
            {
                return cached;
            }

            double width = FontRegistry.MeasureTextWidth(text, fontSize, chain);
            if (_measureCache.Count < MaxCacheEntries)
            {
                _measureCache[key] = width;
            }

            return width;
        }

        public IReadOnlyList<string> Wrap(string text, double maxWidth, double fontSize, ExcelFontStyle style)
        {
            if (text.Length == 0)
            {
                return [];
            }

            int sizeKey = (int)Math.Round(fontSize * 100.0);
            int widthKey = (int)Math.Round(maxWidth * 10.0);
            WrapCacheKey key = new(text, new FontCacheKey(style.Name ?? string.Empty, style.Bold, style.Italic), sizeKey, widthKey);
            if (_wrapCache.TryGetValue(key, out IReadOnlyList<string>? cached))
            {
                return cached;
            }

            IReadOnlyList<string> wrapped = PdfTextWrapper.Wrap(text, maxWidth, fontSize, Resolve(style));
            if (_wrapCache.Count < MaxCacheEntries)
            {
                _wrapCache[key] = wrapped;
            }

            return wrapped;
        }

        private readonly struct FontCacheKey(string family, bool bold, bool italic) : IEquatable<FontCacheKey>
        {
            public string Family { get; } = family;
            public bool Bold { get; } = bold;
            public bool Italic { get; } = italic;

            public bool Equals(FontCacheKey other) =>
                Bold == other.Bold &&
                Italic == other.Italic &&
                string.Equals(Family, other.Family, StringComparison.OrdinalIgnoreCase);

            public override bool Equals(object? obj) => obj is FontCacheKey other && Equals(other);

            public override int GetHashCode() =>
                HashCode.Combine(StringComparer.OrdinalIgnoreCase.GetHashCode(Family), Bold, Italic);
        }

        private readonly struct MeasureCacheKey(string text, FontCacheKey font, int sizeHundredths) : IEquatable<MeasureCacheKey>
        {
            public string Text { get; } = text;
            public FontCacheKey Font { get; } = font;
            public int SizeHundredths { get; } = sizeHundredths;

            public bool Equals(MeasureCacheKey other) =>
                SizeHundredths == other.SizeHundredths &&
                Font.Equals(other.Font) &&
                string.Equals(Text, other.Text, StringComparison.Ordinal);

            public override bool Equals(object? obj) => obj is MeasureCacheKey other && Equals(other);

            public override int GetHashCode() => HashCode.Combine(Text, Font, SizeHundredths);
        }

        private readonly struct WrapCacheKey(string text, FontCacheKey font, int sizeHundredths, int widthTenths) : IEquatable<WrapCacheKey>
        {
            public string Text { get; } = text;
            public FontCacheKey Font { get; } = font;
            public int SizeHundredths { get; } = sizeHundredths;
            public int WidthTenths { get; } = widthTenths;

            public bool Equals(WrapCacheKey other) =>
                SizeHundredths == other.SizeHundredths &&
                WidthTenths == other.WidthTenths &&
                Font.Equals(other.Font) &&
                string.Equals(Text, other.Text, StringComparison.Ordinal);

            public override bool Equals(object? obj) => obj is WrapCacheKey other && Equals(other);

            public override int GetHashCode() => HashCode.Combine(Text, Font, SizeHundredths, WidthTenths);
        }
    }

    private static PdfStandardFont ResolveStandardFont(ExcelFontStyle style) =>
        (style.Bold, style.Italic) switch
        {
            (true, true) => PdfStandardFont.HelveticaBoldOblique,
            (true, false) => PdfStandardFont.HelveticaBold,
            (false, true) => PdfStandardFont.HelveticaOblique,
            _ => PdfStandardFont.Helvetica
        };

    private static FormattedCellDisplay FormatCellWithFormulaOverride(
        WorksheetDescriptor worksheet,
        ParsedCell? cell,
        ExcelCellStyle style,
        CultureInfo culture,
        Func<WorksheetDescriptor, CellAddress, FormulaValue?>? formulaValueResolver,
        out FormulaValueKind? evaluatedKind)
    {
        evaluatedKind = null;
        if (cell is null)
        {
            return new FormattedCellDisplay(string.Empty, null);
        }

        if (!string.IsNullOrWhiteSpace(cell.Formula) && formulaValueResolver is not null)
        {
            FormulaValue? evaluated = formulaValueResolver(worksheet, cell.Address);
            if (evaluated is { } value)
            {
                evaluatedKind = value.Kind;
                return value.Kind switch
                {
                    FormulaValueKind.Number => ExcelValueFormatter.FormatNumeric(value.NumberValue, style.NumberFormatCode, style.IsDateFormat, culture),
                    FormulaValueKind.Boolean => new FormattedCellDisplay(value.BoolValue ? "TRUE" : "FALSE", null),
                    FormulaValueKind.Text => new FormattedCellDisplay(value.TextValue, null),
                    _ => new FormattedCellDisplay(string.Empty, null)
                };
            }
        }

        return ExcelValueFormatter.FormatCell(cell, style, culture);
    }

    private static PdfTextAlignment ResolveHorizontalAlignment(
        ExcelHorizontalAlignment alignment,
        ParsedCell? cell,
        FormulaValueKind? evaluatedKind) =>
        alignment switch
        {
            ExcelHorizontalAlignment.Center or ExcelHorizontalAlignment.CenterContinuous => PdfTextAlignment.Center,
            ExcelHorizontalAlignment.Right => PdfTextAlignment.Right,
            ExcelHorizontalAlignment.Left or ExcelHorizontalAlignment.Justify or ExcelHorizontalAlignment.Distributed or ExcelHorizontalAlignment.Fill => PdfTextAlignment.Left,
            ExcelHorizontalAlignment.General => evaluatedKind switch
            {
                FormulaValueKind.Number => PdfTextAlignment.Right,
                FormulaValueKind.Boolean => PdfTextAlignment.Center,
                FormulaValueKind.Text or FormulaValueKind.Empty => PdfTextAlignment.Left,
                _ => cell?.Kind switch
                {
                    OpenXmlCellKind.Number or OpenXmlCellKind.DateTime => PdfTextAlignment.Right,
                    OpenXmlCellKind.Boolean or OpenXmlCellKind.Error => PdfTextAlignment.Center,
                    _ => PdfTextAlignment.Left
                }
            },
            _ => PdfTextAlignment.Left
        };

    private static double ComputeSpanWidth(int startCol, int endCol, Dictionary<int, double> colWidths)
    {
        double total = 0.0;
        for (int c = startCol; c <= endCol; c++)
        {
            if (colWidths.TryGetValue(c, out double w))
            {
                total += w;
            }
        }

        return total;
    }

    private static void ExpandRowHeightForSpan(
        int startRow,
        int endRow,
        double requiredHeight,
        Dictionary<int, double> rowHeights)
    {
        double currentTotal = 0.0;
        int lastVisibleRow = -1;

        for (int r = startRow; r <= endRow; r++)
        {
            if (rowHeights.TryGetValue(r, out double h))
            {
                currentTotal += h;
                lastVisibleRow = r;
            }
        }

        if (lastVisibleRow > 0 && requiredHeight > currentTotal)
        {
            rowHeights[lastVisibleRow] += requiredHeight - currentTotal;
        }
    }

    private static (double X, double Y, double W, double H) ComputeRectOnPage(
        SheetRenderPlan plan,
        CellRange merge,
        double anchorTopY,
        Dictionary<int, (double TopY, double Height)> rowSlotMap)
    {
        double x = 0.0;
        bool foundX = false;
        double w = 0.0;

        for (int c = merge.Start.Column; c <= merge.End.Column; c++)
        {
            if (plan.ColOffsets.TryGetValue(c, out double off) && plan.ColWidths.TryGetValue(c, out double cw))
            {
                if (!foundX)
                {
                    x = plan.OriginX + (off * plan.Scale);
                    foundX = true;
                }

                w += cw * plan.Scale;
            }
        }

        double h = 0.0;
        for (int r = merge.Start.Row; r <= merge.End.Row; r++)
        {
            if (rowSlotMap.TryGetValue(r, out (double TopY, double Height) slot))
            {
                h += slot.Height;
            }
        }

        return (x, anchorTopY, w, h);
    }

    private sealed record PageSlice(List<int> RepeatedRows, List<int> BodyRows, double? ScaleOverride = null)
    {
        public List<int> AllRows
        {
            get
            {
                List<int> combined = new(RepeatedRows.Count + BodyRows.Count);
                combined.AddRange(RepeatedRows);
                combined.AddRange(BodyRows);
                return combined;
            }
        }
    }

    private sealed record RenderedCellInfo(
        CellAddress Address,
        int EndRow,
        int EndCol,
        ExcelCellStyle Style,
        PdfColor TextColor,
        PdfTextAlignment HorizontalAlignment,
        double EffectiveFontSizePt,
        IReadOnlyList<string> Lines);

    private sealed record SheetRenderPlan(
        ExcelWorksheetModel Model,
        ExcelStyleSheet StyleSheet,
        PdfSize PageSize,
        PdfMargins Margins,
        double Scale,
        double OriginX,
        double OriginY,
        List<int> VisibleCols,
        Dictionary<int, int> ColIndexByCol,
        Dictionary<int, double> ColOffsets,
        Dictionary<int, double> ColWidths,
        Dictionary<int, double> RowHeights,
        Dictionary<CellAddress, RenderedCellInfo> RenderedCells,
        List<PageSlice> Pages);
}
