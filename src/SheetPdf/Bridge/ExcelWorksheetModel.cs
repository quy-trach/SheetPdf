using System.Globalization;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Bridge;

internal sealed record ExcelPageSetup(
    PaperSize PaperSize,
    PageOrientation Orientation,
    PdfMargins Margins,
    double HeaderMarginPt,
    double FooterMarginPt,
    bool FitToPage,
    int FitToWidth,
    int FitToHeight,
    int ScalePercent,
    bool HorizontalCentered,
    bool VerticalCentered,
    bool PrintGridLines,
    CellRange? PrintArea,
    int? PrintTitleStartRow,
    int? PrintTitleEndRow,
    string? OddHeader,
    string? OddFooter,
    bool DifferentFirstPage,
    string? FirstHeader,
    string? FirstFooter);

internal sealed record ExcelDrawingImage(
    PdfImage Image,
    int FromCol,
    double FromColOffsetPt,
    int FromRow,
    double FromRowOffsetPt,
    int? ToCol,
    double? ToColOffsetPt,
    int? ToRow,
    double? ToRowOffsetPt,
    double? ExplicitWidthPt,
    double? ExplicitHeightPt,
    bool IsOneCellSizing);

/// <summary>
/// Parsed geometric and print-layout representation of an OpenXML worksheet:
/// column widths, row heights, hidden rows/columns, cells, merged rectangles,
/// embedded drawing images, print area, repeating title rows, and page setup.
/// </summary>
internal sealed class ExcelWorksheetModel
{
    private const double PointsPerInch = 72.0;
    private const double EmusPerPoint = 12700.0;
    private const double DefaultExcelColWidthChars = 8.43;
    private const double DefaultExcelRowHeightPt = 15.0;

    private readonly Dictionary<int, double> _columnWidthsPt;
    private readonly HashSet<int> _hiddenColumns;
    private readonly Dictionary<int, int> _columnStyles;
    private readonly Dictionary<int, double> _rowHeightsPt;
    private readonly HashSet<int> _hiddenRows;
    private readonly Dictionary<int, int> _rowStyles;
    private readonly Dictionary<CellAddress, ParsedCell> _cells;
    private readonly List<CellRange> _mergedRanges;
    private readonly Dictionary<CellAddress, CellRange> _mergeByTopLeft;
    private readonly Dictionary<CellAddress, CellAddress> _coveredByMerge;
    private readonly List<ExcelDrawingImage> _images;
    private readonly HashSet<int> _horizontalPageBreaks;
    private readonly double _defaultColWidthPt;
    private readonly double _defaultRowHeightPt;

    private ExcelWorksheetModel(
        WorksheetDescriptor descriptor,
        ExcelPageSetup pageSetup,
        double defaultColWidthPt,
        double defaultRowHeightPt,
        Dictionary<int, double> columnWidthsPt,
        HashSet<int> hiddenColumns,
        Dictionary<int, int> columnStyles,
        Dictionary<int, double> rowHeightsPt,
        HashSet<int> hiddenRows,
        Dictionary<int, int> rowStyles,
        Dictionary<CellAddress, ParsedCell> cells,
        List<CellRange> mergedRanges,
        Dictionary<CellAddress, CellRange> mergeByTopLeft,
        Dictionary<CellAddress, CellAddress> coveredByMerge,
        List<ExcelDrawingImage> images,
        HashSet<int> horizontalPageBreaks,
        int minRow,
        int maxRow,
        int minCol,
        int maxCol,
        bool isEmpty)
    {
        Descriptor = descriptor;
        PageSetup = pageSetup;
        _defaultColWidthPt = defaultColWidthPt;
        _defaultRowHeightPt = defaultRowHeightPt;
        _columnWidthsPt = columnWidthsPt;
        _hiddenColumns = hiddenColumns;
        _columnStyles = columnStyles;
        _rowHeightsPt = rowHeightsPt;
        _hiddenRows = hiddenRows;
        _rowStyles = rowStyles;
        _cells = cells;
        _mergedRanges = mergedRanges;
        _mergeByTopLeft = mergeByTopLeft;
        _coveredByMerge = coveredByMerge;
        _images = images;
        _horizontalPageBreaks = horizontalPageBreaks;
        MinRow = minRow;
        MaxRow = maxRow;
        MinCol = minCol;
        MaxCol = maxCol;
        IsEmpty = isEmpty;
    }

    public WorksheetDescriptor Descriptor { get; }

    public ExcelPageSetup PageSetup { get; }

    public int MinRow { get; }

    public int MaxRow { get; }

    public int MinCol { get; }

    public int MaxCol { get; }

    public bool IsEmpty { get; }

    public IReadOnlyDictionary<CellAddress, ParsedCell> Cells => _cells;

    public IReadOnlyList<CellRange> MergedRanges => _mergedRanges;

    public IReadOnlyList<ExcelDrawingImage> Images => _images;

    public IReadOnlySet<int> HorizontalPageBreaks => _horizontalPageBreaks;

    public bool HasHorizontalPageBreakBetween(int previousRow, int nextRow)
    {
        if (_horizontalPageBreaks.Count == 0 || nextRow <= previousRow)
        {
            return false;
        }

        if (_horizontalPageBreaks.Contains(previousRow))
        {
            return true;
        }

        // Handle hidden rows between previousRow and nextRow where a break was placed on a hidden row
        for (int r = previousRow + 1; r < nextRow; r++)
        {
            if (_horizontalPageBreaks.Contains(r))
            {
                return true;
            }
        }

        return false;
    }

    public bool IsColumnHidden(int col) => _hiddenColumns.Contains(col);

    public bool IsRowHidden(int row) => _hiddenRows.Contains(row);

    public double GetColumnWidthPoints(int col)
    {
        if (_hiddenColumns.Contains(col))
        {
            return 0.0;
        }

        return _columnWidthsPt.TryGetValue(col, out double width) ? width : _defaultColWidthPt;
    }

    public double GetRowHeightPoints(int row)
    {
        if (_hiddenRows.Contains(row))
        {
            return 0.0;
        }

        return _rowHeightsPt.TryGetValue(row, out double height) ? height : _defaultRowHeightPt;
    }

    public int GetEffectiveStyleIndex(int row, int col)
    {
        if (_cells.TryGetValue(new CellAddress(row, col), out ParsedCell? cell) && cell.StyleIndex > 0)
        {
            return cell.StyleIndex;
        }

        if (_rowStyles.TryGetValue(row, out int rowStyle) && rowStyle > 0)
        {
            return rowStyle;
        }

        if (_columnStyles.TryGetValue(col, out int colStyle) && colStyle > 0)
        {
            return colStyle;
        }

        return 0;
    }

    public bool TryGetMergeAtTopLeft(CellAddress address, out CellRange range) =>
        _mergeByTopLeft.TryGetValue(address, out range);

    public bool IsCoveredNonAnchorCell(CellAddress address) =>
        _coveredByMerge.ContainsKey(address);

    public bool TryGetMergeAnchor(CellAddress address, out CellAddress anchor) =>
        _coveredByMerge.TryGetValue(address, out anchor);

    public static ExcelWorksheetModel Load(
        WorkbookStructure workbook,
        WorksheetDescriptor worksheet,
        int worksheetIndex,
        ExcelStyleSheet styleSheet,
        XDocument? workbookDocument = null)
    {
        ArgumentNullException.ThrowIfNull(workbook);
        ArgumentNullException.ThrowIfNull(worksheet);
        ArgumentNullException.ThrowIfNull(styleSheet);

        XDocument sheetDoc = workbook.Package.LoadPartXml(worksheet.PartPath, preserveWhitespace: true)
            ?? throw new InvalidDataException($"Worksheet part '{worksheet.PartPath}' was not found.");

        XElement root = sheetDoc.Root
            ?? throw new InvalidDataException($"Worksheet part '{worksheet.PartPath}' has no root element.");

        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(root);

        double mdwPixels = EstimateMaximumDigitWidthPixels(styleSheet.DefaultFont);

        XElement? sheetFormatPr = root.Element(ns + "sheetFormatPr");
        double defaultColChars = ParsePositiveDouble(sheetFormatPr?.Attribute("defaultColWidth")?.Value, DefaultExcelColWidthChars);
        double defaultColWidthPt = ExcelCharWidthToPoints(defaultColChars, mdwPixels);
        double defaultRowHeightPt = ParsePositiveDouble(sheetFormatPr?.Attribute("defaultRowHeight")?.Value, DefaultExcelRowHeightPt);

        Dictionary<int, double> columnWidthsPt = [];
        HashSet<int> hiddenColumns = [];
        Dictionary<int, int> columnStyles = [];

        XElement? colsEl = root.Element(ns + "cols");
        if (colsEl is not null)
        {
            foreach (XElement colEl in colsEl.Elements(ns + "col"))
            {
                if (!TryParseInt(colEl.Attribute("min")?.Value, out int minC) ||
                    !TryParseInt(colEl.Attribute("max")?.Value, out int maxC) ||
                    minC < 1 || maxC < minC)
                {
                    continue;
                }

                // Cap expansion of Excel's trailing dummy range (e.g. min="7" max="16384") to avoid 16k empty entries.
                int cappedMax = Math.Min(maxC, CellAddress.MaxColumn);
                bool isFullTailRange = cappedMax >= 1024 && (cappedMax - minC) > 512;

                bool isHidden = IsTrueAttr(colEl.Attribute("hidden")?.Value);
                bool hasWidth = double.TryParse(colEl.Attribute("width")?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double rawWidth) &&
                                double.IsFinite(rawWidth) && rawWidth >= 0.0;
                bool hasStyle = TryParseInt(colEl.Attribute("style")?.Value, out int styleIdx) && styleIdx > 0;

                if (isFullTailRange && !isHidden)
                {
                    // Treat wide trailing tail definitions as the effective default width for untouched columns.
                    if (hasWidth && rawWidth > 0.0)
                    {
                        defaultColWidthPt = ExcelCharWidthToPoints(rawWidth, mdwPixels);
                    }

                    continue;
                }

                double widthPt = hasWidth
                    ? (rawWidth <= 0.0 ? 0.0 : ExcelCharWidthToPoints(rawWidth, mdwPixels))
                    : defaultColWidthPt;

                for (int c = minC; c <= cappedMax; c++)
                {
                    if (isHidden || (hasWidth && rawWidth <= 0.0))
                    {
                        hiddenColumns.Add(c);
                    }
                    else if (hasWidth)
                    {
                        columnWidthsPt[c] = widthPt;
                    }

                    if (hasStyle)
                    {
                        columnStyles[c] = styleIdx;
                    }
                }
            }
        }

        Dictionary<int, double> rowHeightsPt = [];
        HashSet<int> hiddenRows = [];
        Dictionary<int, int> rowStyles = [];
        Dictionary<CellAddress, ParsedCell> cells = [];

        XElement? sheetData = root.Element(ns + "sheetData");
        if (sheetData is not null)
        {
            int fallbackRow = 0;
            foreach (XElement rowEl in sheetData.Elements(ns + "row"))
            {
                int rowNum = TryParseInt(rowEl.Attribute("r")?.Value, out int parsedRow) && parsedRow >= 1
                    ? parsedRow
                    : fallbackRow + 1;
                fallbackRow = rowNum;

                if (IsTrueAttr(rowEl.Attribute("hidden")?.Value))
                {
                    hiddenRows.Add(rowNum);
                }

                if (double.TryParse(rowEl.Attribute("ht")?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double rowHt) &&
                    double.IsFinite(rowHt))
                {
                    if (rowHt <= 0.0)
                    {
                        hiddenRows.Add(rowNum);
                    }
                    else
                    {
                        rowHeightsPt[rowNum] = rowHt;
                    }
                }

                if (IsTrueAttr(rowEl.Attribute("customFormat")?.Value) &&
                    TryParseInt(rowEl.Attribute("s")?.Value, out int rStyle) && rStyle > 0)
                {
                    rowStyles[rowNum] = rStyle;
                }

                int fallbackCol = 0;
                foreach (XElement cEl in rowEl.Elements(ns + "c"))
                {
                    string? refAttr = cEl.Attribute("r")?.Value;
                    CellAddress address;
                    if (!string.IsNullOrEmpty(refAttr) && CellAddress.TryParse(refAttr, out CellAddress parsedAddr))
                    {
                        address = new CellAddress(parsedAddr.Row, parsedAddr.Column);
                        fallbackCol = address.Column;
                    }
                    else
                    {
                        fallbackCol++;
                        address = new CellAddress(rowNum, fallbackCol);
                    }

                    cells[address] = workbook.ParseCellElement(cEl, address);
                }
            }
        }

        List<CellRange> mergedRanges = [];
        Dictionary<CellAddress, CellRange> mergeByTopLeft = [];
        Dictionary<CellAddress, CellAddress> coveredByMerge = [];

        XElement? mergeCellsEl = root.Element(ns + "mergeCells");
        if (mergeCellsEl is not null)
        {
            foreach (XElement mergeEl in mergeCellsEl.Elements(ns + "mergeCell"))
            {
                string? refVal = mergeEl.Attribute("ref")?.Value;
                if (string.IsNullOrWhiteSpace(refVal) || !CellRange.TryParse(refVal, out CellRange range))
                {
                    continue;
                }

                CellRange normalized = range;
                CellAddress topLeft = new(normalized.Start.Row, normalized.Start.Column);
                if (mergeByTopLeft.ContainsKey(topLeft))
                {
                    continue;
                }

                mergedRanges.Add(normalized);
                mergeByTopLeft[topLeft] = normalized;

                for (int r = normalized.Start.Row; r <= normalized.End.Row; r++)
                {
                    for (int c = normalized.Start.Column; c <= normalized.End.Column; c++)
                    {
                        CellAddress addr = new(r, c);
                        if (addr != topLeft)
                        {
                            coveredByMerge[addr] = topLeft;
                        }
                    }
                }
            }
        }

        List<ExcelDrawingImage> images = ParseDrawingImages(workbook.Package, worksheet.PartPath, root, ns);
        ExcelPageSetup pageSetup = ParsePageSetup(workbook, worksheet, worksheetIndex, root, ns, workbookDocument);
        HashSet<int> horizontalPageBreaks = ParseHorizontalPageBreaks(root, ns);

        (int minRow, int maxRow, int minCol, int maxCol, bool isEmpty) = ComputeUsedBounds(
            cells,
            mergedRanges,
            images,
            styleSheet,
            pageSetup.PrintArea);

        return new ExcelWorksheetModel(
            descriptor: worksheet,
            pageSetup: pageSetup,
            defaultColWidthPt: defaultColWidthPt,
            defaultRowHeightPt: defaultRowHeightPt,
            columnWidthsPt: columnWidthsPt,
            hiddenColumns: hiddenColumns,
            columnStyles: columnStyles,
            rowHeightsPt: rowHeightsPt,
            hiddenRows: hiddenRows,
            rowStyles: rowStyles,
            cells: cells,
            mergedRanges: mergedRanges,
            mergeByTopLeft: mergeByTopLeft,
            coveredByMerge: coveredByMerge,
            images: images,
            horizontalPageBreaks: horizontalPageBreaks,
            minRow: minRow,
            maxRow: maxRow,
            minCol: minCol,
            maxCol: maxCol,
            isEmpty: isEmpty);
    }

    private static HashSet<int> ParseHorizontalPageBreaks(XElement worksheetRoot, XNamespace ns)
    {
        HashSet<int> breaks = [];
        XElement? rowBreaksEl = worksheetRoot.Element(ns + "rowBreaks");
        if (rowBreaksEl is null)
        {
            return breaks;
        }

        foreach (XElement brk in rowBreaksEl.Elements(ns + "brk"))
        {
            if (TryParseInt(brk.Attribute("id")?.Value, out int afterRow) && afterRow >= 1)
            {
                breaks.Add(afterRow);
            }
        }

        return breaks;
    }

    internal static double ExcelCharWidthToPoints(double excelWidthChars, double mdwPixels = 7.0)
    {
        if (!double.IsFinite(excelWidthChars) || excelWidthChars <= 0.0)
        {
            return 0.0;
        }

        // Standard OOXML / Excel MDW character-width to 96-DPI pixels conversion, then to 72-DPI PDF points.
        double pixels = excelWidthChars >= 1.0
            ? (excelWidthChars * mdwPixels) + 5.0
            : excelWidthChars * (mdwPixels + 5.0);

        return pixels * 0.75; // 72 / 96
    }

    private static double EstimateMaximumDigitWidthPixels(ExcelFontStyle defaultFont)
    {
        double baseSize = defaultFont.SizePoints > 0.0 ? defaultFont.SizePoints : 11.0;
        return Math.Max(4.0, 7.0 * (baseSize / 11.0));
    }

    private static ExcelPageSetup ParsePageSetup(
        WorkbookStructure workbook,
        WorksheetDescriptor worksheet,
        int worksheetIndex,
        XElement sheetRoot,
        XNamespace ns,
        XDocument? workbookDoc)
    {
        bool fitToPage = IsTrueAttr(
            sheetRoot.Element(ns + "sheetPr")?.Element(ns + "pageSetUpPr")?.Attribute("fitToPage")?.Value);

        XElement? printOptions = sheetRoot.Element(ns + "printOptions");
        bool horizontalCentered = IsTrueAttr(printOptions?.Attribute("horizontalCentered")?.Value);
        bool verticalCentered = IsTrueAttr(printOptions?.Attribute("verticalCentered")?.Value);
        bool printGridLines = IsTrueAttr(printOptions?.Attribute("gridLines")?.Value);

        XElement? marginsEl = sheetRoot.Element(ns + "pageMargins");
        double leftPt = ParseNonNegativeDouble(marginsEl?.Attribute("left")?.Value, 0.7) * PointsPerInch;
        double rightPt = ParseNonNegativeDouble(marginsEl?.Attribute("right")?.Value, 0.7) * PointsPerInch;
        double topPt = ParseNonNegativeDouble(marginsEl?.Attribute("top")?.Value, 0.75) * PointsPerInch;
        double bottomPt = ParseNonNegativeDouble(marginsEl?.Attribute("bottom")?.Value, 0.75) * PointsPerInch;
        double headerPt = ParseNonNegativeDouble(marginsEl?.Attribute("header")?.Value, 0.3) * PointsPerInch;
        double footerPt = ParseNonNegativeDouble(marginsEl?.Attribute("footer")?.Value, 0.3) * PointsPerInch;

        XElement? setupEl = sheetRoot.Element(ns + "pageSetup");
        PaperSize paperSize = MapPaperSize(setupEl?.Attribute("paperSize")?.Value);
        PageOrientation orientation = string.Equals(
            setupEl?.Attribute("orientation")?.Value,
            "landscape",
            StringComparison.OrdinalIgnoreCase)
            ? PageOrientation.Landscape
            : PageOrientation.Portrait;

        // Per ISO/IEC 29500-1 §18.3.1.64: omitted fitToWidth / fitToHeight default to 1 (0 means automatic/unconstrained).
        int fitToWidth = TryParseInt(setupEl?.Attribute("fitToWidth")?.Value, out int parsedFitW) && parsedFitW >= 0
            ? parsedFitW
            : 1;
        int fitToHeight = TryParseInt(setupEl?.Attribute("fitToHeight")?.Value, out int parsedFitH) && parsedFitH >= 0
            ? parsedFitH
            : 1;
        int scalePercent = TryParseInt(setupEl?.Attribute("scale")?.Value, out int parsedScale) && parsedScale >= 10
            ? Math.Clamp(parsedScale, 10, 400)
            : 100;

        XElement? headerFooterEl = sheetRoot.Element(ns + "headerFooter");
        bool differentFirstPage = IsTrueAttr(headerFooterEl?.Attribute("differentFirst")?.Value);
        string? oddHeader = headerFooterEl?.Element(ns + "oddHeader")?.Value;
        string? oddFooter = headerFooterEl?.Element(ns + "oddFooter")?.Value;
        string? firstHeader = headerFooterEl?.Element(ns + "firstHeader")?.Value;
        string? firstFooter = headerFooterEl?.Element(ns + "firstFooter")?.Value;

        XDocument? wbDoc = workbookDoc ?? workbook.Package.LoadPartXml(workbook.WorkbookPartPath);
        (CellRange? printArea, int? titleStartRow, int? titleEndRow) = ParseDefinedPrintNames(
            wbDoc,
            worksheet.Name,
            worksheetIndex);

        return new ExcelPageSetup(
            PaperSize: paperSize,
            Orientation: orientation,
            Margins: new PdfMargins(topPt, rightPt, bottomPt, leftPt),
            HeaderMarginPt: headerPt,
            FooterMarginPt: footerPt,
            FitToPage: fitToPage,
            FitToWidth: fitToWidth,
            FitToHeight: fitToHeight,
            ScalePercent: scalePercent,
            HorizontalCentered: horizontalCentered,
            VerticalCentered: verticalCentered,
            PrintGridLines: printGridLines,
            PrintArea: printArea,
            PrintTitleStartRow: titleStartRow,
            PrintTitleEndRow: titleEndRow,
            OddHeader: oddHeader,
            OddFooter: oddFooter,
            DifferentFirstPage: differentFirstPage,
            FirstHeader: firstHeader,
            FirstFooter: firstFooter);
    }

    private static (CellRange? PrintArea, int? TitleStartRow, int? TitleEndRow) ParseDefinedPrintNames(
        XDocument? workbookDoc,
        string sheetName,
        int worksheetIndex)
    {
        if (workbookDoc?.Root is null)
        {
            return (null, null, null);
        }

        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(workbookDoc.Root);
        XElement? definedNames = workbookDoc.Root.Element(ns + "definedNames");
        if (definedNames is null)
        {
            return (null, null, null);
        }

        CellRange? printArea = null;
        int? titleStartRow = null;
        int? titleEndRow = null;

        foreach (XElement dn in definedNames.Elements(ns + "definedName"))
        {
            string? name = dn.Attribute("name")?.Value;
            if (string.IsNullOrWhiteSpace(name))
            {
                continue;
            }

            bool isPrintArea = string.Equals(name, "_xlnm.Print_Area", StringComparison.OrdinalIgnoreCase);
            bool isPrintTitles = string.Equals(name, "_xlnm.Print_Titles", StringComparison.OrdinalIgnoreCase);
            if (!isPrintArea && !isPrintTitles)
            {
                continue;
            }

            if (TryParseInt(dn.Attribute("localSheetId")?.Value, out int localSheetId) &&
                localSheetId != worksheetIndex)
            {
                continue;
            }

            string formula = dn.Value.Trim();
            if (string.IsNullOrEmpty(formula))
            {
                continue;
            }

            foreach (string part in SplitTopLevelComma(formula))
            {
                if (!TryStripMatchingSheetPrefix(part.Trim(), sheetName, out string refPart))
                {
                    continue;
                }

                if (isPrintArea)
                {
                    if (CellRange.TryParse(refPart, out CellRange parsedArea))
                    {
                        printArea = parsedArea;
                        break;
                    }
                }
                else if (isPrintTitles)
                {
                    if (TryParseRowRange(refPart, out int rStart, out int rEnd))
                    {
                        titleStartRow = rStart;
                        titleEndRow = rEnd;
                    }
                }
            }
        }

        return (printArea, titleStartRow, titleEndRow);
    }

    private static List<ExcelDrawingImage> ParseDrawingImages(
        XlsxPackage package,
        string worksheetPartPath,
        XElement sheetRoot,
        XNamespace sheetNs)
    {
        List<ExcelDrawingImage> result = [];
        List<XElement> drawingElements = sheetRoot.Elements(sheetNs + "drawing").ToList();
        if (drawingElements.Count == 0)
        {
            return result;
        }

        string sheetRelsPath = XlsxPackage.GetRelsPathForPart(worksheetPartPath);
        Dictionary<string, (string Type, string TargetPartPath)> sheetRels =
            WorkbookStructure.LoadRelationships(package, sheetRelsPath);

        foreach (XElement drawingEl in drawingElements)
        {
            string? relId = OpenXmlNamespaces.GetRelationshipId(drawingEl);
            if (string.IsNullOrEmpty(relId) ||
                !sheetRels.TryGetValue(relId, out (string Type, string TargetPartPath) target) ||
                !package.HasPart(target.TargetPartPath))
            {
                continue;
            }

            XDocument? drawingDoc = package.LoadPartXml(target.TargetPartPath);
            if (drawingDoc?.Root is null)
            {
                continue;
            }

            string drawingRelsPath = XlsxPackage.GetRelsPathForPart(target.TargetPartPath);
            Dictionary<string, (string Type, string TargetPartPath)> drawingRels =
                WorkbookStructure.LoadRelationships(package, drawingRelsPath);

            Dictionary<string, PdfImage?> imageCache = new(StringComparer.OrdinalIgnoreCase);

            foreach (XElement anchor in drawingDoc.Root.Elements())
            {
                string localName = anchor.Name.LocalName;
                if (!string.Equals(localName, "twoCellAnchor", StringComparison.Ordinal) &&
                    !string.Equals(localName, "oneCellAnchor", StringComparison.Ordinal))
                {
                    continue;
                }

                XElement? pic = anchor.Elements().FirstOrDefault(e => e.Name.LocalName == "pic");
                if (pic is null)
                {
                    continue;
                }

                XElement? blip = pic.Descendants().FirstOrDefault(e => e.Name.LocalName == "blip");
                string? embedRelId = blip is not null ? OpenXmlNamespaces.GetRelationshipId(blip, "embed") : null;
                if (string.IsNullOrEmpty(embedRelId) ||
                    !drawingRels.TryGetValue(embedRelId, out (string Type, string TargetPartPath) imgTarget))
                {
                    continue;
                }

                if (!imageCache.TryGetValue(imgTarget.TargetPartPath, out PdfImage? pdfImage))
                {
                    pdfImage = TryDecodePackageImage(package, imgTarget.TargetPartPath);
                    imageCache[imgTarget.TargetPartPath] = pdfImage;
                }

                if (pdfImage is null)
                {
                    continue;
                }

                XElement? fromEl = anchor.Elements().FirstOrDefault(e => e.Name.LocalName == "from");
                if (!TryParseAnchorPoint(fromEl, out int fromCol, out double fromColOffPt, out int fromRow, out double fromRowOffPt))
                {
                    continue;
                }

                int? toCol = null;
                double? toColOffPt = null;
                int? toRow = null;
                double? toRowOffPt = null;
                double? explicitWidthPt = null;
                double? explicitHeightPt = null;

                bool isOneCell = string.Equals(localName, "oneCellAnchor", StringComparison.Ordinal) ||
                                 string.Equals(anchor.Attribute("editAs")?.Value, "oneCell", StringComparison.OrdinalIgnoreCase);

                XElement? toEl = anchor.Elements().FirstOrDefault(e => e.Name.LocalName == "to");
                if (TryParseAnchorPoint(toEl, out int tc, out double tcOff, out int tr, out double trOff))
                {
                    toCol = tc;
                    toColOffPt = tcOff;
                    toRow = tr;
                    toRowOffPt = trOff;
                }

                XElement? extEl = anchor.Elements().FirstOrDefault(e =>
                        e.Name.LocalName == "ext" &&
                        e.Attribute("cx") is not null &&
                        e.Attribute("cy") is not null)
                    ?? pic.Descendants().FirstOrDefault(e =>
                        e.Name.LocalName == "ext" &&
                        e.Attribute("cx") is not null &&
                        e.Attribute("cy") is not null);
                if (extEl is not null &&
                    long.TryParse(extEl.Attribute("cx")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out long cx) &&
                    long.TryParse(extEl.Attribute("cy")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out long cy) &&
                    cx > 0 && cy > 0)
                {
                    explicitWidthPt = cx / EmusPerPoint;
                    explicitHeightPt = cy / EmusPerPoint;
                }

                result.Add(new ExcelDrawingImage(
                    Image: pdfImage,
                    FromCol: fromCol,
                    FromColOffsetPt: fromColOffPt,
                    FromRow: fromRow,
                    FromRowOffsetPt: fromRowOffPt,
                    ToCol: toCol,
                    ToColOffsetPt: toColOffPt,
                    ToRow: toRow,
                    ToRowOffsetPt: toRowOffPt,
                    ExplicitWidthPt: explicitWidthPt,
                    ExplicitHeightPt: explicitHeightPt,
                    IsOneCellSizing: isOneCell));
            }
        }

        return result;
    }

    private static PdfImage? TryDecodePackageImage(XlsxPackage package, string mediaPartPath)
    {
        byte[]? bytes = package.GetPartBytes(mediaPartPath);
        if (bytes is null || bytes.Length == 0)
        {
            return null;
        }

        try
        {
            return PdfImage.FromBytes(bytes);
        }
        catch (Exception ex) when (ex is InvalidDataException or NotSupportedException)
        {
            // Gracefully skip unsupported image formats (e.g., EMF, WMF, SVG) rather than failing PDF export.
            return null;
        }
    }

    private static bool TryParseAnchorPoint(
        XElement? pointEl,
        out int oneBasedCol,
        out double colOffsetPt,
        out int oneBasedRow,
        out double rowOffsetPt)
    {
        oneBasedCol = 1;
        colOffsetPt = 0.0;
        oneBasedRow = 1;
        rowOffsetPt = 0.0;

        if (pointEl is null)
        {
            return false;
        }

        string? colText = pointEl.Elements().FirstOrDefault(e => e.Name.LocalName == "col")?.Value;
        string? rowText = pointEl.Elements().FirstOrDefault(e => e.Name.LocalName == "row")?.Value;
        if (!TryParseInt(colText, out int zeroCol) || !TryParseInt(rowText, out int zeroRow) ||
            zeroCol < 0 || zeroRow < 0)
        {
            return false;
        }

        string? colOffText = pointEl.Elements().FirstOrDefault(e => e.Name.LocalName == "colOff")?.Value;
        string? rowOffText = pointEl.Elements().FirstOrDefault(e => e.Name.LocalName == "rowOff")?.Value;
        long.TryParse(colOffText, NumberStyles.Integer, CultureInfo.InvariantCulture, out long colOffEmu);
        long.TryParse(rowOffText, NumberStyles.Integer, CultureInfo.InvariantCulture, out long rowOffEmu);

        oneBasedCol = zeroCol + 1;
        oneBasedRow = zeroRow + 1;
        colOffsetPt = Math.Max(0.0, colOffEmu / EmusPerPoint);
        rowOffsetPt = Math.Max(0.0, rowOffEmu / EmusPerPoint);
        return true;
    }

    private static (int MinRow, int MaxRow, int MinCol, int MaxCol, bool IsEmpty) ComputeUsedBounds(
        Dictionary<CellAddress, ParsedCell> cells,
        List<CellRange> mergedRanges,
        List<ExcelDrawingImage> images,
        ExcelStyleSheet styleSheet,
        CellRange? printArea)
    {
        if (printArea is { } area)
        {
            return (area.Start.Row, area.End.Row, area.Start.Column, area.End.Column, false);
        }

        const int maxTrailingEmptyStyledRows = 10;
        const int maxTrailingEmptyStyledCols = 5;

        int contentMaxRow = 0;
        int contentMaxCol = 0;
        int styledMaxRow = 0;
        int styledMaxCol = 0;

        void ExpandContent(int r, int c)
        {
            if (r > contentMaxRow)
            {
                contentMaxRow = r;
            }

            if (c > contentMaxCol)
            {
                contentMaxCol = c;
            }
        }

        void ExpandStyled(int r, int c)
        {
            if (r > styledMaxRow)
            {
                styledMaxRow = r;
            }

            if (c > styledMaxCol)
            {
                styledMaxCol = c;
            }
        }

        foreach (ParsedCell cell in cells.Values)
        {
            bool hasContent = cell.Kind != OpenXmlCellKind.Empty || !string.IsNullOrEmpty(cell.Formula);
            if (hasContent)
            {
                ExpandContent(cell.Address.Row, cell.Address.Column);
                ExpandStyled(cell.Address.Row, cell.Address.Column);
                continue;
            }

            if (cell.StyleIndex > 0)
            {
                ExcelCellStyle style = styleSheet.GetStyle(cell.StyleIndex);
                if (style.FillColor.HasValue || style.Border.HasAnyBorder)
                {
                    ExpandStyled(cell.Address.Row, cell.Address.Column);
                }
            }
        }

        foreach (CellRange merge in mergedRanges)
        {
            bool hasContent = false;
            bool hasStyle = false;
            for (int r = merge.Start.Row; r <= merge.End.Row && !hasContent; r++)
            {
                for (int c = merge.Start.Column; c <= merge.End.Column; c++)
                {
                    if (cells.TryGetValue(new CellAddress(r, c), out ParsedCell? cell))
                    {
                        if (cell.Kind != OpenXmlCellKind.Empty || !string.IsNullOrEmpty(cell.Formula))
                        {
                            hasContent = true;
                            break;
                        }

                        ExcelCellStyle style = styleSheet.GetStyle(cell.StyleIndex);
                        if (style.FillColor.HasValue || style.Border.HasAnyBorder)
                        {
                            hasStyle = true;
                        }
                    }
                }
            }

            if (hasContent)
            {
                ExpandContent(merge.End.Row, merge.End.Column);
                ExpandStyled(merge.End.Row, merge.End.Column);
            }
            else if (hasStyle)
            {
                ExpandStyled(merge.End.Row, merge.End.Column);
            }
        }

        foreach (ExcelDrawingImage img in images)
        {
            ExpandContent(img.FromRow, img.FromCol);
            ExpandStyled(img.FromRow, img.FromCol);
            if (img.ToRow.HasValue && img.ToCol.HasValue)
            {
                ExpandContent(img.ToRow.Value, img.ToCol.Value);
                ExpandStyled(img.ToRow.Value, img.ToCol.Value);
            }
        }

        if (styledMaxRow == 0 || styledMaxCol == 0)
        {
            return (1, 1, 1, 1, true);
        }

        // Guard against real-world spreadsheets where an entire column was formatted with borders/fills
        // thousands of rows past the last cell containing actual content or images.
        int maxRow = contentMaxRow > 0 && (styledMaxRow - contentMaxRow) > maxTrailingEmptyStyledRows
            ? contentMaxRow
            : styledMaxRow;
        int maxCol = contentMaxCol > 0 && (styledMaxCol - contentMaxCol) > maxTrailingEmptyStyledCols
            ? contentMaxCol
            : styledMaxCol;

        return (1, maxRow, 1, maxCol, false);
    }

    private static PaperSize MapPaperSize(string? paperSizeAttr) =>
        TryParseInt(paperSizeAttr, out int code)
            ? code switch
            {
                1 => PaperSize.Letter,
                5 => PaperSize.Legal,
                8 => PaperSize.A3,
                9 => PaperSize.A4,
                11 => PaperSize.A5,
                _ => PaperSize.A4
            }
            : PaperSize.A4;

    private static List<string> SplitTopLevelComma(string formula)
    {
        List<string> parts = [];
        bool inSingleQuote = false;
        int start = 0;

        for (int i = 0; i < formula.Length; i++)
        {
            char ch = formula[i];
            if (ch == '\'')
            {
                inSingleQuote = !inSingleQuote;
            }
            else if (ch == ',' && !inSingleQuote)
            {
                parts.Add(formula[start..i]);
                start = i + 1;
            }
        }

        parts.Add(formula[start..]);
        return parts;
    }

    private static bool TryStripMatchingSheetPrefix(string expr, string expectedSheetName, out string refPart)
    {
        refPart = expr;
        int bang = expr.LastIndexOf('!');
        if (bang < 0)
        {
            return true;
        }

        string rawSheet = expr[..bang].Trim();
        if (rawSheet.Length >= 2 && rawSheet[0] == '\'' && rawSheet[^1] == '\'')
        {
            rawSheet = rawSheet[1..^1].Replace("''", "'", StringComparison.Ordinal);
        }

        if (!string.Equals(rawSheet, expectedSheetName, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        refPart = expr[(bang + 1)..].Trim();
        return true;
    }

    private static bool TryParseRowRange(string refPart, out int startRow, out int endRow)
    {
        startRow = 0;
        endRow = 0;

        string[] halves = refPart.Split(':');
        if (halves.Length != 2)
        {
            return false;
        }

        string a = halves[0].Trim().TrimStart('$');
        string b = halves[1].Trim().TrimStart('$');

        if (int.TryParse(a, NumberStyles.Integer, CultureInfo.InvariantCulture, out int r1) &&
            int.TryParse(b, NumberStyles.Integer, CultureInfo.InvariantCulture, out int r2) &&
            r1 >= 1 && r2 >= 1)
        {
            startRow = Math.Min(r1, r2);
            endRow = Math.Max(r1, r2);
            return true;
        }

        return false;
    }

    private static bool IsTrueAttr(string? value) =>
        string.Equals(value, "1", StringComparison.Ordinal) ||
        string.Equals(value, "true", StringComparison.OrdinalIgnoreCase);

    private static bool TryParseInt(string? value, out int result) =>
        int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out result);

    private static double ParsePositiveDouble(string? value, double fallback) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed) &&
        double.IsFinite(parsed) && parsed > 0.0
            ? parsed
            : fallback;

    private static double ParseNonNegativeDouble(string? value, double fallback) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed) &&
        double.IsFinite(parsed) && parsed >= 0.0
            ? parsed
            : fallback;
}
