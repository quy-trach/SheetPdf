namespace SheetPdf.Bridge;

internal enum ExcelBorderStyle
{
    None = 0,
    Hair,
    Thin,
    Dotted,
    Dashed,
    DashDot,
    DashDotDot,
    Medium,
    MediumDashed,
    MediumDashDot,
    MediumDashDotDot,
    SlantDashDot,
    Thick,
    Double
}

internal enum ExcelHorizontalAlignment
{
    General = 0,
    Left,
    Center,
    Right,
    Fill,
    Justify,
    CenterContinuous,
    Distributed
}

internal enum ExcelVerticalAlignment
{
    Top = 0,
    Center,
    Bottom,
    Justify,
    Distributed
}

internal readonly record struct ExcelBorderSide(ExcelBorderStyle Style, PdfColor Color)
{
    public static ExcelBorderSide None { get; } = new(ExcelBorderStyle.None, PdfColor.Black);

    public bool HasLine => Style != ExcelBorderStyle.None;

    public bool IsDouble => Style == ExcelBorderStyle.Double;

    public double GetLineWidthPoints() =>
        Style switch
        {
            ExcelBorderStyle.None => 0.0,
            ExcelBorderStyle.Hair => 0.25,
            ExcelBorderStyle.Thin
                or ExcelBorderStyle.Dotted
                or ExcelBorderStyle.Dashed
                or ExcelBorderStyle.DashDot
                or ExcelBorderStyle.DashDotDot
                or ExcelBorderStyle.Double => 0.5,
            ExcelBorderStyle.Medium
                or ExcelBorderStyle.MediumDashed
                or ExcelBorderStyle.MediumDashDot
                or ExcelBorderStyle.MediumDashDotDot
                or ExcelBorderStyle.SlantDashDot => 1.0,
            ExcelBorderStyle.Thick => 1.75,
            _ => 0.5
        };

    public PdfLineStyle GetPdfLineStyle() =>
        Style switch
        {
            ExcelBorderStyle.Dotted => PdfLineStyle.Dotted,
            ExcelBorderStyle.Dashed or ExcelBorderStyle.MediumDashed => PdfLineStyle.Dashed,
            ExcelBorderStyle.DashDot
                or ExcelBorderStyle.DashDotDot
                or ExcelBorderStyle.MediumDashDot
                or ExcelBorderStyle.MediumDashDotDot
                or ExcelBorderStyle.SlantDashDot => PdfLineStyle.DashDot,
            _ => PdfLineStyle.Solid
        };
}

internal sealed record ExcelBorder(
    ExcelBorderSide Left,
    ExcelBorderSide Right,
    ExcelBorderSide Top,
    ExcelBorderSide Bottom)
{
    public static ExcelBorder None { get; } = new(
        ExcelBorderSide.None,
        ExcelBorderSide.None,
        ExcelBorderSide.None,
        ExcelBorderSide.None);

    public bool HasAnyBorder => Left.HasLine || Right.HasLine || Top.HasLine || Bottom.HasLine;
}

internal sealed record ExcelFontStyle(
    string Name,
    double SizePoints,
    bool Bold,
    bool Italic,
    bool Underline,
    bool Strikethrough,
    PdfColor Color)
{
    public static ExcelFontStyle Default { get; } = new(
        "Calibri",
        11.0,
        Bold: false,
        Italic: false,
        Underline: false,
        Strikethrough: false,
        PdfColor.Black);
}

internal sealed record ExcelAlignment(
    ExcelHorizontalAlignment Horizontal,
    ExcelVerticalAlignment Vertical,
    bool WrapText,
    int Indent,
    bool ShrinkToFit,
    int TextRotation)
{
    public static ExcelAlignment Default { get; } = new(
        ExcelHorizontalAlignment.General,
        ExcelVerticalAlignment.Bottom,
        WrapText: false,
        Indent: 0,
        ShrinkToFit: false,
        TextRotation: 0);
}

internal sealed record ExcelCellStyle(
    int StyleIndex,
    int NumberFormatId,
    string NumberFormatCode,
    bool IsDateFormat,
    bool IsTextFormat,
    ExcelFontStyle Font,
    PdfColor? FillColor,
    ExcelBorder Border,
    ExcelAlignment Alignment)
{
    public static ExcelCellStyle Default { get; } = new(
        StyleIndex: 0,
        NumberFormatId: 0,
        NumberFormatCode: "General",
        IsDateFormat: false,
        IsTextFormat: false,
        Font: ExcelFontStyle.Default,
        FillColor: null,
        Border: ExcelBorder.None,
        Alignment: ExcelAlignment.Default);
}
