using System.Globalization;

namespace SheetPdf;

/// <summary>
/// Configuration options controlling how an Excel workbook or rendered template is converted to PDF.
/// </summary>
public sealed class PdfExportOptions
{
    /// <summary>
    /// Gets or sets an optional <see cref="FontRegistry"/> used to resolve Unicode TrueType fonts
    /// (<c>.ttf</c>/<c>.ttc</c>) for Vietnamese, Chinese, and multilingual scripts.
    /// When <see langword="null"/>, SheetPdf automatically loads available enterprise system fonts
    /// and falls back gracefully to built-in Standard 14 Helvetica if no TrueType fonts are installed.
    /// </summary>
    public FontRegistry? Fonts { get; set; }

    /// <summary>
    /// Gets or sets whether embedded TrueType fonts are subsetted to only used glyphs.
    /// Defaults to <see langword="true"/> for compact PDF output.
    /// </summary>
    public bool SubsetFonts { get; set; } = true;

    /// <summary>
    /// Gets or sets an optional worksheet name to export.
    /// When <see langword="null"/>, <see cref="SheetIndex"/> is consulted; if both are <see langword="null"/>,
    /// all visible worksheets in the workbook are exported in order.
    /// </summary>
    public string? SheetName { get; set; }

    /// <summary>
    /// Gets or sets an optional 0-based worksheet index to export when <see cref="SheetName"/> is <see langword="null"/>.
    /// Useful when exporting only the primary worksheet (e.g., <c>0</c>) across templates with varying sheet names
    /// or secondary reference/lookup tabs.
    /// </summary>
    public int? SheetIndex { get; set; }

    /// <summary>
    /// Gets or sets an optional paper size override.
    /// When <see langword="null"/>, the worksheet's OpenXML <c>&lt;pageSetup paperSize="..."/&gt;</c> setting is used (defaulting to A4).
    /// </summary>
    public PaperSize? PaperSize { get; set; }

    /// <summary>
    /// Gets or sets an optional page orientation override.
    /// When <see langword="null"/>, the worksheet's OpenXML <c>&lt;pageSetup orientation="..."/&gt;</c> setting is used (defaulting to Portrait).
    /// </summary>
    public PageOrientation? Orientation { get; set; }

    /// <summary>
    /// Gets or sets optional page margins in PDF points.
    /// When <see langword="null"/>, the worksheet's OpenXML <c>&lt;pageMargins&gt;</c> values are used.
    /// </summary>
    public PdfMargins? Margins { get; set; }

    /// <summary>
    /// Gets or sets an optional horizontal fit-to-1-page-wide override.
    /// When <see langword="null"/>, SheetPdf honors the worksheet's <c>fitToPage</c>/<c>fitToWidth</c> settings
    /// and automatically prevents horizontal column clipping when content exceeds printable width.
    /// Set to <see langword="true"/> to force fitting all columns onto one page width, or <see langword="false"/> to use raw worksheet scale.
    /// </summary>
    public bool? FitToPagesWide { get; set; }

    /// <summary>
    /// Gets or sets whether in-memory formula evaluation (<c>SUM</c>, <c>COUNT</c>, <c>AVERAGE</c>, arithmetic, etc.)
    /// is performed before PDF rendering so newly rendered template formulas display exact computed values.
    /// Defaults to <see langword="true"/>.
    /// </summary>
    public bool EvaluateFormulas { get; set; } = true;

    /// <summary>
    /// Gets or sets whether light worksheet gridlines are drawn behind cells even when the workbook does not enable <c>printOptions/@gridLines</c>.
    /// Defaults to <see langword="false"/>.
    /// </summary>
    public bool ShowGridLines { get; set; }

    /// <summary>
    /// Gets or sets whether rows containing wrapped or multi-line text automatically expand in height
    /// so wrapped lines are never clipped. Defaults to <see langword="true"/>.
    /// </summary>
    public bool AutoExpandWrappedRowHeights { get; set; } = true;

    /// <summary>
    /// Gets or sets whether non-merged cells whose text exceeds the cell width and cannot overflow into an empty
    /// adjacent cell are automatically wrapped even when the worksheet template did not enable <c>wrapText</c>.
    /// Defaults to <see langword="false"/> to preserve strict Excel clipping behavior unless opted in.
    /// </summary>
    public bool WrapOverflowingCells { get; set; }

    /// <summary>
    /// Gets or sets whether each section delimited by explicit horizontal page breaks (<c>&lt;rowBreaks&gt;</c>,
    /// such as multi-row <c>{{#Collection:pagebreak}}</c> forms) is scaled down vertically when needed
    /// so the entire section fits cleanly on a single PDF page without spilling trailing rows onto an extra page.
    /// Defaults to <see langword="false"/>.
    /// </summary>
    public bool FitPageBreakSectionsToOnePage { get; set; }

    /// <summary>
    /// Gets or sets the culture used when formatting Excel numeric and date <c>numFmt</c> values.
    /// Defaults to <see cref="CultureInfo.InvariantCulture"/>.
    /// </summary>
    public CultureInfo Culture { get; set; } = CultureInfo.InvariantCulture;

    /// <summary>
    /// Gets or sets an optional centered page footer template supporting <c>{Page}</c>, <c>{TotalPages}</c>, and <c>{SheetName}</c>.
    /// When <see langword="null"/>, SheetPdf honors the worksheet's native Excel <c>&lt;headerFooter&gt;</c> definition if present.
    /// </summary>
    public string? FooterTemplate { get; set; }

    /// <summary>
    /// Gets or sets optional PDF <c>/Info</c> metadata embedded in the generated document.
    /// </summary>
    public PdfMetadata? Metadata { get; set; }
}
