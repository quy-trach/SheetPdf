using System.Globalization;

namespace SheetPdf;

/// <summary>
/// Configures styling, formatting, column auto-sizing, freeze panes, and AutoFilter behavior
/// for template-free <c>.xlsx</c> exports created by <see cref="ExcelExporter"/>.
/// </summary>
public sealed class ExcelExportOptions
{
    /// <summary>
    /// Gets or sets the worksheet name for single-sheet exports.
    /// Defaults to <c>Sheet1</c>.
    /// </summary>
    public string SheetName { get; set; } = "Sheet1";

    /// <summary>
    /// Gets or sets a value indicating whether a header row is written as Row 1.
    /// Defaults to <see langword="true"/>.
    /// </summary>
    public bool IncludeHeader { get; set; } = true;

    /// <summary>
    /// Gets or sets a value indicating whether column widths are calculated automatically from header and cell contents
    /// (accounting for wide CJK characters).
    /// Defaults to <see langword="true"/>.
    /// </summary>
    public bool AutoFitColumns { get; set; } = true;

    /// <summary>
    /// Gets or sets the maximum character width applied when <see cref="AutoFitColumns"/> is enabled.
    /// Defaults to <c>60</c>.
    /// </summary>
    public double MaxColumnWidth { get; set; } = 60.0;

    /// <summary>
    /// Gets or sets the minimum character width applied when <see cref="AutoFitColumns"/> is enabled.
    /// Defaults to <c>10</c>.
    /// </summary>
    public double MinColumnWidth { get; set; } = 10.0;

    /// <summary>
    /// Gets or sets a value indicating whether Row 1 is frozen when <see cref="IncludeHeader"/> is <see langword="true"/>.
    /// Defaults to <see langword="true"/>.
    /// </summary>
    public bool FreezeHeaderRow { get; set; } = true;

    /// <summary>
    /// Gets or sets a value indicating whether Excel AutoFilter dropdowns are enabled on the header row.
    /// Defaults to <see langword="true"/>.
    /// </summary>
    public bool EnableAutoFilter { get; set; } = true;

    /// <summary>
    /// Gets or sets a value indicating whether default enterprise table styling (bold tinted header, thin cell borders, alignments) is applied.
    /// Defaults to <see langword="true"/>.
    /// </summary>
    public bool ApplyTableStyling { get; set; } = true;

    /// <summary>
    /// Gets or sets the Excel number format code for date-only values (<see cref="DateOnly"/> or midnight <see cref="DateTime"/>).
    /// Defaults to <c>yyyy/mm/dd</c>.
    /// </summary>
    public string DateFormat { get; set; } = "yyyy/mm/dd";

    /// <summary>
    /// Gets or sets the Excel number format code for <see cref="DateTime"/> values containing a non-zero time component.
    /// Defaults to <c>yyyy/mm/dd hh:mm</c>.
    /// </summary>
    public string DateTimeFormat { get; set; } = "yyyy/mm/dd hh:mm";

    /// <summary>
    /// Gets or sets the Excel number format code for integer values.
    /// Defaults to <c>#,##0</c>.
    /// </summary>
    public string IntegerFormat { get; set; } = "#,##0";

    /// <summary>
    /// Gets or sets the Excel number format code for decimal and floating-point values.
    /// Defaults to <c>#,##0.00</c>.
    /// </summary>
    public string DecimalFormat { get; set; } = "#,##0.00";

    /// <summary>
    /// Gets or sets the worksheet font family name.
    /// Defaults to <c>Calibri</c>.
    /// </summary>
    public string FontName { get; set; } = "Calibri";

    /// <summary>
    /// Gets or sets the worksheet font size in points.
    /// Defaults to <c>11</c>.
    /// </summary>
    public double FontSize { get; set; } = 11.0;

    /// <summary>
    /// Gets or sets the fallback culture used when stringifying custom non-primitive objects.
    /// Defaults to <see cref="CultureInfo.InvariantCulture"/>.
    /// </summary>
    public CultureInfo Culture { get; set; } = CultureInfo.InvariantCulture;
}
