namespace SheetPdf;

/// <summary>
/// Horizontal text alignment inside an Excel worksheet cell.
/// </summary>
public enum CellHorizontalAlignment
{
    /// <summary>Excel default alignment (left for text, right for numbers).</summary>
    General = 0,

    /// <summary>Aligns content to the left edge of the cell.</summary>
    Left = 1,

    /// <summary>Centers content horizontally within the cell.</summary>
    Center = 2,

    /// <summary>Aligns content to the right edge of the cell.</summary>
    Right = 3,

    /// <summary>Repeats content to fill the cell width.</summary>
    Fill = 4,

    /// <summary>Justifies wrapped lines across the cell width.</summary>
    Justify = 5
}

/// <summary>
/// Vertical text alignment inside an Excel worksheet cell.
/// </summary>
public enum CellVerticalAlignment
{
    /// <summary>Aligns content to the top of the cell.</summary>
    Top = 0,

    /// <summary>Centers content vertically within the cell.</summary>
    Center = 1,

    /// <summary>Aligns content to the bottom of the cell.</summary>
    Bottom = 2,

    /// <summary>Distributes wrapped lines vertically across the cell height.</summary>
    Justify = 3
}

/// <summary>
/// Border stroke style for an Excel cell edge.
/// </summary>
public enum CellBorderStyle
{
    /// <summary>No border line.</summary>
    None = 0,

    /// <summary>Standard thin solid line.</summary>
    Thin = 1,

    /// <summary>Medium-weight solid line.</summary>
    Medium = 2,

    /// <summary>Thick solid line.</summary>
    Thick = 3,

    /// <summary>Thin dashed line.</summary>
    Dashed = 4,

    /// <summary>Thin dotted line.</summary>
    Dotted = 5,

    /// <summary>Double thin line (commonly used for financial totals).</summary>
    DoubleLine = 6
}

/// <summary>
/// Describes dynamic cell formatting applied via <see cref="RenderedWorkbook.SetCell(int, int, object?, CellStyle?)"/>
/// or <see cref="RenderedWorkbook.SetRangeStyle(int, int, int, int, CellStyle)"/>.
/// Properties left <see langword="null"/> inherit from the target cell's existing template style (or workbook default).
/// </summary>
public sealed record CellStyle
{
    /// <summary>Gets or sets the font family name (e.g., <c>Calibri</c>, <c>Arial</c>).</summary>
    public string? FontName { get; init; }

    /// <summary>Gets or sets the font size in points.</summary>
    public double? FontSize { get; init; }

    /// <summary>Gets or sets a value indicating whether the font is bold.</summary>
    public bool? Bold { get; init; }

    /// <summary>Gets or sets a value indicating whether the font is italic.</summary>
    public bool? Italic { get; init; }

    /// <summary>Gets or sets a value indicating whether the font is underlined.</summary>
    public bool? Underline { get; init; }

    /// <summary>Gets or sets the text color.</summary>
    public PdfColor? FontColor { get; init; }

    /// <summary>Gets or sets the solid background fill color.</summary>
    public PdfColor? BackgroundColor { get; init; }

    /// <summary>Gets or sets the left border line style.</summary>
    public CellBorderStyle? BorderLeft { get; init; }

    /// <summary>Gets or sets the right border line style.</summary>
    public CellBorderStyle? BorderRight { get; init; }

    /// <summary>Gets or sets the top border line style.</summary>
    public CellBorderStyle? BorderTop { get; init; }

    /// <summary>Gets or sets the bottom border line style.</summary>
    public CellBorderStyle? BorderBottom { get; init; }

    /// <summary>Gets or sets the color applied to borders specified on this style (defaults to black).</summary>
    public PdfColor? BorderColor { get; init; }

    /// <summary>
    /// Gets or sets the Excel number format code (e.g., <c>#,##0</c>, <c>#,##0.00000</c>, <c>yyyy/mm/dd</c>, <c>@</c>).
    /// </summary>
    public string? NumberFormat { get; init; }

    /// <summary>Gets or sets the horizontal text alignment.</summary>
    public CellHorizontalAlignment? HorizontalAlignment { get; init; }

    /// <summary>Gets or sets the vertical text alignment.</summary>
    public CellVerticalAlignment? VerticalAlignment { get; init; }

    /// <summary>Gets or sets a value indicating whether text wraps across multiple lines within the cell.</summary>
    public bool? WrapText { get; init; }

    /// <summary>
    /// Returns a copy of this style with all four border edges set to <paramref name="style"/>.
    /// </summary>
    /// <param name="style">Border line style for all four sides.</param>
    /// <param name="color">Optional border color override.</param>
    /// <returns>A new <see cref="CellStyle"/> instance with updated borders.</returns>
    public CellStyle WithAllBorders(CellBorderStyle style = CellBorderStyle.Thin, PdfColor? color = null) =>
        this with
        {
            BorderLeft = style,
            BorderRight = style,
            BorderTop = style,
            BorderBottom = style,
            BorderColor = color ?? BorderColor
        };

    /// <summary>
    /// Creates a <see cref="CellStyle"/> with all four edges set to <paramref name="style"/>.
    /// </summary>
    /// <param name="style">Border line style for all four sides.</param>
    /// <param name="color">Optional border color.</param>
    /// <returns>A new <see cref="CellStyle"/> instance.</returns>
    public static CellStyle AllBorders(CellBorderStyle style = CellBorderStyle.Thin, PdfColor? color = null) =>
        new CellStyle().WithAllBorders(style, color);

    /// <summary>
    /// Merges <paramref name="overlay"/> on top of <paramref name="baseStyle"/>, preferring non-null values from <paramref name="overlay"/>.
    /// </summary>
    internal static CellStyle Merge(CellStyle? baseStyle, CellStyle overlay)
    {
        if (baseStyle is null)
        {
            return overlay;
        }

        return new CellStyle
        {
            FontName = overlay.FontName ?? baseStyle.FontName,
            FontSize = overlay.FontSize ?? baseStyle.FontSize,
            Bold = overlay.Bold ?? baseStyle.Bold,
            Italic = overlay.Italic ?? baseStyle.Italic,
            Underline = overlay.Underline ?? baseStyle.Underline,
            FontColor = overlay.FontColor ?? baseStyle.FontColor,
            BackgroundColor = overlay.BackgroundColor ?? baseStyle.BackgroundColor,
            BorderLeft = overlay.BorderLeft ?? baseStyle.BorderLeft,
            BorderRight = overlay.BorderRight ?? baseStyle.BorderRight,
            BorderTop = overlay.BorderTop ?? baseStyle.BorderTop,
            BorderBottom = overlay.BorderBottom ?? baseStyle.BorderBottom,
            BorderColor = overlay.BorderColor ?? baseStyle.BorderColor,
            NumberFormat = overlay.NumberFormat ?? baseStyle.NumberFormat,
            HorizontalAlignment = overlay.HorizontalAlignment ?? baseStyle.HorizontalAlignment,
            VerticalAlignment = overlay.VerticalAlignment ?? baseStyle.VerticalAlignment,
            WrapText = overlay.WrapText ?? baseStyle.WrapText
        };
    }

    internal bool HasAnyOverride =>
        FontName is not null ||
        FontSize.HasValue ||
        Bold.HasValue ||
        Italic.HasValue ||
        Underline.HasValue ||
        FontColor.HasValue ||
        BackgroundColor.HasValue ||
        BorderLeft.HasValue ||
        BorderRight.HasValue ||
        BorderTop.HasValue ||
        BorderBottom.HasValue ||
        BorderColor.HasValue ||
        NumberFormat is not null ||
        HorizontalAlignment.HasValue ||
        VerticalAlignment.HasValue ||
        WrapText.HasValue;
}
