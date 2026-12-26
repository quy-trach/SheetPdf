namespace SheetPdf;

/// <summary>
/// Page margins in PDF points (<c>1 pt = 1/72 inch</c>).
/// </summary>
public readonly record struct PdfMargins
{
    /// <summary>
    /// Initializes page margins with explicit top, right, bottom, and left values in PDF points.
    /// </summary>
    public PdfMargins(double top, double right, double bottom, double left)
    {
        ValidateMargin(top, nameof(top));
        ValidateMargin(right, nameof(right));
        ValidateMargin(bottom, nameof(bottom));
        ValidateMargin(left, nameof(left));

        Top = top;
        Right = right;
        Bottom = bottom;
        Left = left;
    }

    /// <summary>Top margin in PDF points.</summary>
    public double Top { get; }

    /// <summary>Right margin in PDF points.</summary>
    public double Right { get; }

    /// <summary>Bottom margin in PDF points.</summary>
    public double Bottom { get; }

    /// <summary>Left margin in PDF points.</summary>
    public double Left { get; }

    /// <summary>Standard enterprise report margin (36 pt = 0.5 inch on all sides).</summary>
    public static PdfMargins Normal => new(36, 36, 36, 36);

    /// <summary>Compact table report margin (24 pt on all sides).</summary>
    public static PdfMargins Narrow => new(24, 24, 24, 24);

    /// <summary>Creates equal margins on all four edges.</summary>
    public static PdfMargins All(double points) => new(points, points, points, points);

    private static void ValidateMargin(double value, string name)
    {
        if (!double.IsFinite(value) || value < 0)
        {
            throw new ArgumentOutOfRangeException(name, value, "Margin must be finite and non-negative.");
        }
    }
}

/// <summary>
/// Vertical text alignment within a table cell.
/// </summary>
public enum PdfVerticalAlignment
{
    /// <summary>Aligns text to the top padding edge of the cell.</summary>
    Top,

    /// <summary>Vertically centers text within the cell.</summary>
    Middle,

    /// <summary>Aligns text to the bottom padding edge of the cell.</summary>
    Bottom
}

/// <summary>
/// Reusable visual styling options for table header or body cells.
/// </summary>
public sealed class PdfCellStyle
{
    /// <summary>Optional font family name resolved from the document's <see cref="FontRegistry"/>.</summary>
    public string? FontFamily { get; set; }

    /// <summary>Font size in PDF points. Defaults to <c>9.5</c>.</summary>
    public double FontSize { get; set; } = 9.5;

    /// <summary>Whether text is rendered bold.</summary>
    public bool Bold { get; set; }

    /// <summary>Whether text is rendered italic.</summary>
    public bool Italic { get; set; }

    /// <summary>Text foreground color. Defaults to <see cref="PdfColor.Black"/>.</summary>
    public PdfColor TextColor { get; set; } = PdfColor.Black;

    /// <summary>Optional cell background fill color.</summary>
    public PdfColor? BackgroundColor { get; set; }

    /// <summary>Horizontal padding inside the left and right cell edges in points. Defaults to <c>6</c>.</summary>
    public double PaddingHorizontal { get; set; } = 6;

    /// <summary>Vertical padding inside the top and bottom cell edges in points. Defaults to <c>5</c>.</summary>
    public double PaddingVertical { get; set; } = 5;

    /// <summary>Vertical alignment inside the cell. Defaults to <see cref="PdfVerticalAlignment.Middle"/>.</summary>
    public PdfVerticalAlignment VerticalAlignment { get; set; } = PdfVerticalAlignment.Middle;
}

/// <summary>
/// Defines a column in a <see cref="PdfTable"/> with either a fixed point width or a proportional weight.
/// </summary>
public sealed class PdfTableColumn
{
    /// <summary>
    /// Initializes a new table column.
    /// </summary>
    /// <param name="header">Column header caption.</param>
    /// <param name="width">Optional fixed width in PDF points. Leave <see langword="null"/> to size proportionally using <paramref name="weight"/>.</param>
    /// <param name="weight">Relative proportional weight used when <paramref name="width"/> is <see langword="null"/>. Defaults to <c>1.0</c>.</param>
    /// <param name="alignment">Default horizontal alignment for body cells in this column.</param>
    /// <param name="headerAlignment">Optional horizontal alignment override for the header cell.</param>
    public PdfTableColumn(
        string header,
        double? width = null,
        double weight = 1.0,
        PdfTextAlignment alignment = PdfTextAlignment.Left,
        PdfTextAlignment? headerAlignment = null)
    {
        ArgumentNullException.ThrowIfNull(header);
        if (width.HasValue && (!double.IsFinite(width.Value) || width.Value <= 0))
        {
            throw new ArgumentOutOfRangeException(nameof(width), width, "Column width must be finite and greater than zero.");
        }

        if (!double.IsFinite(weight) || weight <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(weight), weight, "Column weight must be finite and greater than zero.");
        }

        Header = header;
        Width = width;
        Weight = weight;
        Alignment = alignment;
        HeaderAlignment = headerAlignment;
    }

    /// <summary>Column header text.</summary>
    public string Header { get; }

    /// <summary>Optional fixed column width in PDF points.</summary>
    public double? Width { get; }

    /// <summary>Proportional column weight when <see cref="Width"/> is <see langword="null"/>.</summary>
    public double Weight { get; }

    /// <summary>Default horizontal alignment for body cells in this column.</summary>
    public PdfTextAlignment Alignment { get; }

    /// <summary>Optional horizontal alignment for the column header cell (defaults to <see cref="Alignment"/>).</summary>
    public PdfTextAlignment? HeaderAlignment { get; }
}

/// <summary>
/// Represents a single cell inside a <see cref="PdfTableRow"/>, with optional column span and style overrides.
/// </summary>
public sealed class PdfTableCell
{
    /// <summary>
    /// Initializes a new table cell with text content.
    /// </summary>
    public PdfTableCell(string text)
    {
        Text = text ?? string.Empty;
    }

    /// <summary>Cell text content (may contain explicit <c>\n</c> line breaks).</summary>
    public string Text { get; set; }

    /// <summary>Number of columns spanned by this cell. Defaults to <c>1</c>.</summary>
    public int ColSpan { get; set; } = 1;

    /// <summary>Optional horizontal alignment override.</summary>
    public PdfTextAlignment? Alignment { get; set; }

    /// <summary>Optional bold override.</summary>
    public bool? Bold { get; set; }

    /// <summary>Optional italic override.</summary>
    public bool? Italic { get; set; }

    /// <summary>Optional text color override.</summary>
    public PdfColor? TextColor { get; set; }

    /// <summary>Optional cell background fill override.</summary>
    public PdfColor? BackgroundColor { get; set; }

    /// <summary>Optional font size override in points.</summary>
    public double? FontSize { get; set; }
}

/// <summary>
/// Represents a single row inside a <see cref="PdfTable"/>.
/// </summary>
public sealed class PdfTableRow
{
    /// <summary>
    /// Initializes a new table row containing the specified cells.
    /// </summary>
    public PdfTableRow(IReadOnlyList<PdfTableCell> cells, bool isHeader = false)
    {
        ArgumentNullException.ThrowIfNull(cells);
        Cells = cells;
        IsHeader = isHeader;
    }

    /// <summary>Cells belonging to this row.</summary>
    public IReadOnlyList<PdfTableCell> Cells { get; }

    /// <summary>Indicates whether this row is styled as a header row.</summary>
    public bool IsHeader { get; }

    /// <summary>Optional row-wide background fill override.</summary>
    public PdfColor? BackgroundColor { get; set; }

    /// <summary>Optional minimum row height override in PDF points.</summary>
    public double? MinHeight { get; set; }
}

/// <summary>
/// Multi-page flow table model supporting auto-wrapped cells, column spans, alternating row fills,
/// and automatic repeating headers across page breaks.
/// </summary>
public sealed class PdfTable
{
    private readonly List<PdfTableColumn> _columns = [];
    private readonly List<PdfTableRow> _rows = [];

    /// <summary>Gets the columns defined for this table.</summary>
    public IReadOnlyList<PdfTableColumn> Columns => _columns;

    /// <summary>Gets the body rows added to this table.</summary>
    public IReadOnlyList<PdfTableRow> Rows => _rows;

    /// <summary>
    /// Gets or sets a value indicating whether the column header row is drawn at the top of the table.
    /// Defaults to <see langword="true"/>.
    /// </summary>
    public bool ShowHeader { get; set; } = true;

    /// <summary>
    /// Gets or sets a value indicating whether the header row is automatically repeated at the top of every subsequent page
    /// when the table spans multiple pages. Defaults to <see langword="true"/>.
    /// </summary>
    public bool RepeatHeader { get; set; } = true;

    /// <summary>Gets or sets the cell grid border color. Defaults to <see cref="PdfColor.LightGray"/>.</summary>
    public PdfColor BorderColor { get; set; } = PdfColor.LightGray;

    /// <summary>Gets or sets the cell grid border width in points. Defaults to <c>0.5</c>.</summary>
    public double BorderWidth { get; set; } = 0.5;

    /// <summary>Gets or sets the optional alternating (odd-index) body row tint color.</summary>
    public PdfColor? AlternateRowColor { get; set; } = PdfColor.FromHex("#F9FAFC");

    /// <summary>Gets or sets the minimum height of each table row in points. Defaults to <c>20</c>.</summary>
    public double MinRowHeight { get; set; } = 20;

    /// <summary>Gets the default style applied to the header row.</summary>
    public PdfCellStyle HeaderStyle { get; } = new()
    {
        FontSize = 9.5,
        Bold = true,
        TextColor = PdfColor.White,
        BackgroundColor = PdfColor.Navy,
        PaddingHorizontal = 6,
        PaddingVertical = 6
    };

    /// <summary>Gets the default style applied to body rows.</summary>
    public PdfCellStyle BodyStyle { get; } = new()
    {
        FontSize = 9.0,
        Bold = false,
        TextColor = PdfColor.Black,
        BackgroundColor = PdfColor.White,
        PaddingHorizontal = 6,
        PaddingVertical = 5
    };

    /// <summary>Appends a column definition to the table.</summary>
    public PdfTable AddColumn(
        string header,
        double? width = null,
        double weight = 1.0,
        PdfTextAlignment alignment = PdfTextAlignment.Left,
        PdfTextAlignment? headerAlignment = null)
    {
        _columns.Add(new PdfTableColumn(header, width, weight, alignment, headerAlignment));
        return this;
    }

    /// <summary>Appends a simple text body row to the table.</summary>
    public PdfTable AddRow(params string[] cellValues)
    {
        ArgumentNullException.ThrowIfNull(cellValues);
        var cells = new PdfTableCell[cellValues.Length];
        for (int i = 0; i < cellValues.Length; i++)
        {
            cells[i] = new PdfTableCell(cellValues[i]);
        }

        _rows.Add(new PdfTableRow(cells));
        return this;
    }

    /// <summary>Appends a customized body row (supporting <see cref="PdfTableCell.ColSpan"/> and per-cell styling).</summary>
    public PdfTable AddRow(IReadOnlyList<PdfTableCell> cells, PdfColor? rowBackground = null, double? minHeight = null)
    {
        _rows.Add(new PdfTableRow(cells)
        {
            BackgroundColor = rowBackground,
            MinHeight = minHeight
        });
        return this;
    }
}
