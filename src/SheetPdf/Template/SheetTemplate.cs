using System.Globalization;
using System.Xml.Linq;
using SheetPdf.OpenXml;
using SheetPdf.Template;

namespace SheetPdf;

/// <summary>
/// Entry point for compiling and rendering OpenXML (<c>.xlsx</c>) templates.
/// </summary>
public static class SheetTemplate
{
    /// <summary>
    /// Compiles an <c>.xlsx</c> template file into an immutable, thread-safe <see cref="CompiledSheetTemplate"/> blueprint.
    /// </summary>
    /// <param name="templatePath">Path to the <c>.xlsx</c> template file.</param>
    /// <param name="options">Optional template configuration.</param>
    /// <returns>A thread-safe compiled template blueprint.</returns>
    public static CompiledSheetTemplate Compile(string templatePath, TemplateOptions? options = null)
    {
        TemplateOptions frozen = (options ?? new TemplateOptions()).CloneFrozen();
        XlsxPackage package = XlsxPackage.Load(templatePath, frozen.MaxDecompressedBytes);
        return new CompiledSheetTemplate(package, frozen);
    }

    /// <summary>
    /// Compiles an <c>.xlsx</c> template stream into an immutable, thread-safe <see cref="CompiledSheetTemplate"/> blueprint.
    /// </summary>
    /// <param name="templateStream">Readable stream containing the <c>.xlsx</c> template.</param>
    /// <param name="options">Optional template configuration.</param>
    /// <returns>A thread-safe compiled template blueprint.</returns>
    public static CompiledSheetTemplate Compile(Stream templateStream, TemplateOptions? options = null)
    {
        TemplateOptions frozen = (options ?? new TemplateOptions()).CloneFrozen();
        XlsxPackage package = XlsxPackage.Load(templateStream, frozen.MaxDecompressedBytes);
        return new CompiledSheetTemplate(package, frozen);
    }

    /// <summary>
    /// Compiles an <c>.xlsx</c> template byte array into an immutable, thread-safe <see cref="CompiledSheetTemplate"/> blueprint.
    /// </summary>
    /// <param name="templateBytes">Byte array containing the <c>.xlsx</c> template.</param>
    /// <param name="options">Optional template configuration.</param>
    /// <returns>A thread-safe compiled template blueprint.</returns>
    public static CompiledSheetTemplate Compile(byte[] templateBytes, TemplateOptions? options = null)
    {
        TemplateOptions frozen = (options ?? new TemplateOptions()).CloneFrozen();
        XlsxPackage package = XlsxPackage.Load(templateBytes, frozen.MaxDecompressedBytes);
        return new CompiledSheetTemplate(package, frozen);
    }

    /// <summary>
    /// Compiles and immediately renders an <c>.xlsx</c> template file against <paramref name="data"/>.
    /// </summary>
    /// <param name="templatePath">Path to the <c>.xlsx</c> template file.</param>
    /// <param name="data">Data model (POCO, record, anonymous object, or dictionary).</param>
    /// <param name="options">Optional template configuration.</param>
    /// <returns>A <see cref="RenderedWorkbook"/> ready for hybrid overrides and export.</returns>
    public static RenderedWorkbook Render(string templatePath, object? data, TemplateOptions? options = null) =>
        Compile(templatePath, options).Render(data);

    /// <summary>
    /// Compiles and immediately renders an <c>.xlsx</c> template stream against <paramref name="data"/>.
    /// </summary>
    /// <param name="templateStream">Readable stream containing the <c>.xlsx</c> template.</param>
    /// <param name="data">Data model (POCO, record, anonymous object, or dictionary).</param>
    /// <param name="options">Optional template configuration.</param>
    /// <returns>A <see cref="RenderedWorkbook"/> ready for hybrid overrides and export.</returns>
    public static RenderedWorkbook Render(Stream templateStream, object? data, TemplateOptions? options = null) =>
        Compile(templateStream, options).Render(data);

    /// <summary>
    /// Compiles and immediately renders an <c>.xlsx</c> template byte array against <paramref name="data"/>.
    /// </summary>
    /// <param name="templateBytes">Byte array containing the <c>.xlsx</c> template.</param>
    /// <param name="data">Data model (POCO, record, anonymous object, or dictionary).</param>
    /// <param name="options">Optional template configuration.</param>
    /// <returns>A <see cref="RenderedWorkbook"/> ready for hybrid overrides and export.</returns>
    public static RenderedWorkbook Render(byte[] templateBytes, object? data, TemplateOptions? options = null) =>
        Compile(templateBytes, options).Render(data);
}

/// <summary>
/// Represents an immutable, thread-safe compiled <c>.xlsx</c> template blueprint that can render multiple documents concurrently.
/// </summary>
public sealed class CompiledSheetTemplate
{
    private readonly XlsxPackage _blueprint;
    private readonly TemplateOptions _options;

    internal CompiledSheetTemplate(XlsxPackage blueprint, TemplateOptions frozenOptions)
    {
        _blueprint = blueprint;
        _options = frozenOptions;

        // Validate workbook structure eagerly on compile
        _ = WorkbookStructure.Load(_blueprint);
    }

    /// <summary>
    /// Renders a new workbook instance from this compiled blueprint using <paramref name="data"/>.
    /// This method is thread-safe and does not mutate the compiled blueprint.
    /// </summary>
    /// <param name="data">Data model (POCO, record, anonymous object, or dictionary).</param>
    /// <returns>A mutable <see cref="RenderedWorkbook"/> ready for hybrid overrides and export.</returns>
    public RenderedWorkbook Render(object? data)
    {
        XlsxPackage workingPackage = _blueprint.Clone();
        RenderedWorkbook rendered = new(workingPackage, _options);
        rendered.BindModel(data);
        return rendered;
    }
}

/// <summary>
/// Represents a rendered workbook instance supporting coordinate overrides (<see cref="SetCell(string, object?)"/>),
/// dynamic cell and range styling (<see cref="CellStyle"/>), column/row auto-fitting (<see cref="AutoFitColumns(double, double)"/>),
/// text replacements (<see cref="ReplaceText(string, string?)"/>), and binary <c>.xlsx</c> / <c>.pdf</c> output.
/// </summary>
public sealed class RenderedWorkbook
{
    private readonly XlsxPackage _package;
    private readonly TemplateOptions _options;
    private readonly WorkbookStructure _workbook;
    private readonly Dictionary<string, XDocument> _loadedSheetDocs = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _dirtySheetParts = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, WorksheetPatchBuffer> _patchBuffers = new(StringComparer.OrdinalIgnoreCase);
    private readonly string _stylesPartPath;
    private readonly DynamicStyleComposer _styleComposer;
    private bool _valuesModified;
    private bool _needsFlush;

    internal RenderedWorkbook(XlsxPackage package, TemplateOptions options)
    {
        _package = package;
        _options = options;
        _workbook = WorkbookStructure.Load(package);
        _stylesPartPath = ResolveStylesPartPath();
        XDocument? stylesDoc = _package.LoadPartXml(_stylesPartPath);
        _styleComposer = new DynamicStyleComposer(stylesDoc, _workbook.Styles);
    }

    /// <summary>
    /// Writes a typed value directly to <paramref name="cellAddress"/> on the first worksheet while preserving cell styling.
    /// </summary>
    /// <param name="cellAddress">A1 cell coordinate (e.g., <c>B2</c>).</param>
    /// <param name="value">Value to write (<see cref="string"/>, numbers, <see cref="DateTime"/>, <see cref="DateOnly"/>, <see cref="bool"/>, or <see langword="null"/>).</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetCell(string cellAddress, object? value) =>
        SetCell(CellAddress.Parse(cellAddress), _workbook.GetWorksheet(), value, style: null);

    /// <summary>
    /// Writes a typed value and optional dynamic <paramref name="style"/> to <paramref name="cellAddress"/> on the first worksheet.
    /// </summary>
    /// <param name="cellAddress">Strongly-typed 1-based cell address.</param>
    /// <param name="value">Value to write.</param>
    /// <param name="style">Optional dynamic cell formatting merged over the cell's existing template style.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetCell(CellAddress cellAddress, object? value, CellStyle? style = null) =>
        SetCell(cellAddress, _workbook.GetWorksheet(), value, style);

    /// <summary>
    /// Applies a dynamic <see cref="CellStyle"/> to <paramref name="cellAddress"/> on the first worksheet without changing its value.
    /// </summary>
    /// <param name="cellAddress">A1 cell coordinate (e.g., <c>B2</c>).</param>
    /// <param name="style">Dynamic cell formatting merged over the cell's existing template style.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetCellStyle(string cellAddress, CellStyle style)
    {
        ArgumentNullException.ThrowIfNull(style);
        CellAddress addr = CellAddress.Parse(cellAddress);
        return SetRangeStyle(_workbook.GetWorksheet(), addr.Row, addr.Column, addr.Row, addr.Column, style);
    }

    /// <summary>
    /// Applies a dynamic <see cref="CellStyle"/> to the 1-based <paramref name="row"/> and <paramref name="column"/> on the first worksheet without changing its value.
    /// </summary>
    /// <param name="row">1-based row index.</param>
    /// <param name="column">1-based column index.</param>
    /// <param name="style">Dynamic cell formatting merged over the cell's existing template style.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetCellStyle(int row, int column, CellStyle style)
    {
        ArgumentNullException.ThrowIfNull(style);
        return SetRangeStyle(_workbook.GetWorksheet(), row, column, row, column, style);
    }

    /// <summary>
    /// Applies a dynamic <see cref="CellStyle"/> to <paramref name="cellAddress"/> on <paramref name="sheetName"/> without changing its value.
    /// </summary>
    /// <param name="sheetName">Target worksheet name (case-insensitive).</param>
    /// <param name="cellAddress">A1 cell coordinate (e.g., <c>B2</c>).</param>
    /// <param name="style">Dynamic cell formatting merged over the cell's existing template style.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetCellStyle(string sheetName, string cellAddress, CellStyle style)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        ArgumentNullException.ThrowIfNull(style);
        CellAddress addr = CellAddress.Parse(cellAddress);
        return SetRangeStyle(_workbook.GetWorksheet(sheetName), addr.Row, addr.Column, addr.Row, addr.Column, style);
    }

    /// <summary>
    /// Writes a typed value directly to the 1-based <paramref name="row"/> and <paramref name="column"/> on the first worksheet.
    /// </summary>
    /// <param name="row">1-based row index.</param>
    /// <param name="column">1-based column index.</param>
    /// <param name="value">Value to write.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetCell(int row, int column, object? value) =>
        SetCell(new CellAddress(row, column), _workbook.GetWorksheet(), value, style: null);

    /// <summary>
    /// Writes a typed value and optional dynamic <paramref name="style"/> to the 1-based <paramref name="row"/> and <paramref name="column"/> on the first worksheet.
    /// </summary>
    /// <param name="row">1-based row index.</param>
    /// <param name="column">1-based column index.</param>
    /// <param name="value">Value to write.</param>
    /// <param name="style">Optional dynamic cell formatting merged over the cell's existing template style.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetCell(int row, int column, object? value, CellStyle? style) =>
        SetCell(new CellAddress(row, column), _workbook.GetWorksheet(), value, style);

    /// <summary>
    /// Writes a typed value directly to <paramref name="cellAddress"/> on the specified <paramref name="sheetName"/>.
    /// </summary>
    /// <param name="sheetName">Target worksheet name (case-insensitive).</param>
    /// <param name="cellAddress">A1 cell coordinate (e.g., <c>C4</c>).</param>
    /// <param name="value">Value to write.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetCell(string sheetName, string cellAddress, object? value)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        return SetCell(CellAddress.Parse(cellAddress), _workbook.GetWorksheet(sheetName), value, style: null);
    }

    /// <summary>
    /// Writes a typed value and optional dynamic <paramref name="style"/> to <paramref name="cellAddress"/> on the specified <paramref name="sheetName"/>.
    /// </summary>
    /// <param name="sheetName">Target worksheet name (case-insensitive).</param>
    /// <param name="cellAddress">A1 cell coordinate (e.g., <c>C4</c>).</param>
    /// <param name="value">Value to write.</param>
    /// <param name="style">Optional dynamic cell formatting merged over the cell's existing template style.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetCell(string sheetName, string cellAddress, object? value, CellStyle? style)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        return SetCell(CellAddress.Parse(cellAddress), _workbook.GetWorksheet(sheetName), value, style);
    }

    /// <summary>
    /// Writes a typed value directly to the 1-based <paramref name="row"/> and <paramref name="column"/> on the specified <paramref name="sheetName"/>.
    /// </summary>
    /// <param name="sheetName">Target worksheet name (case-insensitive).</param>
    /// <param name="row">1-based row index.</param>
    /// <param name="column">1-based column index.</param>
    /// <param name="value">Value to write.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetCell(string sheetName, int row, int column, object? value)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        return SetCell(new CellAddress(row, column), _workbook.GetWorksheet(sheetName), value, style: null);
    }

    /// <summary>
    /// Writes a typed value and optional dynamic <paramref name="style"/> to the 1-based <paramref name="row"/> and <paramref name="column"/> on the specified <paramref name="sheetName"/>.
    /// </summary>
    /// <param name="sheetName">Target worksheet name (case-insensitive).</param>
    /// <param name="row">1-based row index.</param>
    /// <param name="column">1-based column index.</param>
    /// <param name="value">Value to write.</param>
    /// <param name="style">Optional dynamic cell formatting merged over the cell's existing template style.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetCell(string sheetName, int row, int column, object? value, CellStyle? style)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        return SetCell(new CellAddress(row, column), _workbook.GetWorksheet(sheetName), value, style);
    }

    /// <summary>
    /// Applies a dynamic <see cref="CellStyle"/> across the specified A1 <paramref name="cellRange"/> (e.g., <c>L5:CI5</c>) on the first worksheet
    /// without altering existing cell values or formulas.
    /// </summary>
    /// <param name="cellRange">A1 range reference such as <c>A1:G20</c> or a single cell address.</param>
    /// <param name="style">Dynamic formatting to merge onto every cell in the range.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetRangeStyle(string cellRange, CellStyle style)
    {
        ArgumentNullException.ThrowIfNull(style);
        CellRange range = CellRange.Parse(cellRange);
        return SetRangeStyle(_workbook.GetWorksheet(), range.Start.Row, range.Start.Column, range.End.Row, range.End.Column, style);
    }

    /// <summary>
    /// Applies a dynamic <see cref="CellStyle"/> across the inclusive 1-based rectangular range on the first worksheet
    /// without altering existing cell values or formulas.
    /// </summary>
    /// <param name="startRow">1-based starting row index.</param>
    /// <param name="startColumn">1-based starting column index.</param>
    /// <param name="endRow">1-based ending row index.</param>
    /// <param name="endColumn">1-based ending column index.</param>
    /// <param name="style">Dynamic formatting to merge onto every cell in the range.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetRangeStyle(int startRow, int startColumn, int endRow, int endColumn, CellStyle style)
    {
        ArgumentNullException.ThrowIfNull(style);
        return SetRangeStyle(_workbook.GetWorksheet(), startRow, startColumn, endRow, endColumn, style);
    }

    /// <summary>
    /// Applies a dynamic <see cref="CellStyle"/> across <paramref name="cellRange"/> on the specified <paramref name="sheetName"/>.
    /// </summary>
    /// <param name="sheetName">Target worksheet name (case-insensitive).</param>
    /// <param name="cellRange">A1 range reference such as <c>A1:G20</c>.</param>
    /// <param name="style">Dynamic formatting to merge onto every cell in the range.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetRangeStyle(string sheetName, string cellRange, CellStyle style)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        ArgumentNullException.ThrowIfNull(style);
        CellRange range = CellRange.Parse(cellRange);
        return SetRangeStyle(_workbook.GetWorksheet(sheetName), range.Start.Row, range.Start.Column, range.End.Row, range.End.Column, style);
    }

    /// <summary>
    /// Applies a dynamic <see cref="CellStyle"/> across the inclusive 1-based rectangular range on the specified <paramref name="sheetName"/>.
    /// </summary>
    /// <param name="sheetName">Target worksheet name (case-insensitive).</param>
    /// <param name="startRow">1-based starting row index.</param>
    /// <param name="startColumn">1-based starting column index.</param>
    /// <param name="endRow">1-based ending row index.</param>
    /// <param name="endColumn">1-based ending column index.</param>
    /// <param name="style">Dynamic formatting to merge onto every cell in the range.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetRangeStyle(string sheetName, int startRow, int startColumn, int endRow, int endColumn, CellStyle style)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        ArgumentNullException.ThrowIfNull(style);
        return SetRangeStyle(_workbook.GetWorksheet(sheetName), startRow, startColumn, endRow, endColumn, style);
    }

    /// <summary>
    /// Sets the explicit column width in Excel character units for the 1-based <paramref name="column"/> on the first worksheet.
    /// </summary>
    /// <param name="column">1-based column index (<c>1..16384</c>).</param>
    /// <param name="width">Column width in Excel character units (must be positive and finite).</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetColumnWidth(int column, double width) =>
        SetColumnWidth(_workbook.GetWorksheet(), column, width);

    /// <summary>
    /// Sets the explicit column width in Excel character units for the 1-based <paramref name="column"/> on <paramref name="sheetName"/>.
    /// </summary>
    /// <param name="sheetName">Target worksheet name (case-insensitive).</param>
    /// <param name="column">1-based column index (<c>1..16384</c>).</param>
    /// <param name="width">Column width in Excel character units (must be positive and finite).</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetColumnWidth(string sheetName, int column, double width)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        return SetColumnWidth(_workbook.GetWorksheet(sheetName), column, width);
    }

    /// <summary>
    /// Sets the explicit row height in points for the 1-based <paramref name="row"/> on the first worksheet.
    /// </summary>
    /// <param name="row">1-based row index (<c>1..1048576</c>).</param>
    /// <param name="heightPoints">Row height in points (must be positive and finite, typically <c>1..409</c>).</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetRowHeight(int row, double heightPoints) =>
        SetRowHeight(_workbook.GetWorksheet(), row, heightPoints);

    /// <summary>
    /// Sets the explicit row height in points for the 1-based <paramref name="row"/> on <paramref name="sheetName"/>.
    /// </summary>
    /// <param name="sheetName">Target worksheet name (case-insensitive).</param>
    /// <param name="row">1-based row index (<c>1..1048576</c>).</param>
    /// <param name="heightPoints">Row height in points (must be positive and finite).</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetRowHeight(string sheetName, int row, double heightPoints)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        return SetRowHeight(_workbook.GetWorksheet(sheetName), row, heightPoints);
    }

    /// <summary>
    /// Inserts a manual horizontal page break immediately after 1-based row <paramref name="afterRow"/> on the first worksheet
    /// so row <c>afterRow + 1</c> starts at the top of a new page in both Excel Print Preview and PDF export.
    /// </summary>
    /// <param name="afterRow">1-based row index after which the page breaks (<c>1..1048576</c>).</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook AddHorizontalPageBreak(int afterRow) =>
        AddHorizontalPageBreak(_workbook.GetWorksheet(), afterRow);

    /// <summary>
    /// Inserts a manual horizontal page break immediately after 1-based row <paramref name="afterRow"/> on <paramref name="sheetName"/>.
    /// </summary>
    /// <param name="sheetName">Target worksheet name (case-insensitive).</param>
    /// <param name="afterRow">1-based row index after which the page breaks (<c>1..1048576</c>).</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook AddHorizontalPageBreak(string sheetName, int afterRow)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        return AddHorizontalPageBreak(_workbook.GetWorksheet(sheetName), afterRow);
    }

    /// <summary>
    /// Automatically computes and applies optimal column widths across all populated columns on the first worksheet,
    /// accounting for formatted numbers, dates, bold fonts, CJK wide characters, and horizontally merged cells.
    /// </summary>
    /// <param name="minWidth">Minimum column width in Excel character units (defaults to <c>8.0</c>).</param>
    /// <param name="maxWidth">Maximum column width in Excel character units (defaults to <c>180.0</c>).</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook AutoFitColumns(double minWidth = 8.0, double maxWidth = 180.0) =>
        AutoFitColumns(_workbook.GetWorksheet(), minWidth, maxWidth);

    /// <summary>
    /// Automatically computes and applies optimal column widths across all populated columns on <paramref name="sheetName"/>.
    /// </summary>
    /// <param name="sheetName">Target worksheet name (case-insensitive).</param>
    /// <param name="minWidth">Minimum column width in Excel character units (defaults to <c>8.0</c>).</param>
    /// <param name="maxWidth">Maximum column width in Excel character units (defaults to <c>180.0</c>).</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook AutoFitColumns(string sheetName, double minWidth = 8.0, double maxWidth = 180.0)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        return AutoFitColumns(_workbook.GetWorksheet(sheetName), minWidth, maxWidth);
    }

    /// <summary>
    /// Automatically expands row heights on the first worksheet to fit multi-line (<c>\n</c>) and wrapped text cleanly.
    /// </summary>
    /// <param name="minHeight">Minimum row height in points (defaults to <c>15.0</c>).</param>
    /// <param name="maxHeight">Maximum row height in points (defaults to <c>409.0</c>, Excel's upper limit).</param>
    /// <param name="shrinkToFit">When <see langword="false"/> (default), existing taller template rows are preserved; when <see langword="true"/>, rows may also shrink to fit.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook AutoFitRows(double minHeight = 15.0, double maxHeight = 409.0, bool shrinkToFit = false) =>
        AutoFitRows(_workbook.GetWorksheet(), minHeight, maxHeight, shrinkToFit);

    /// <summary>
    /// Automatically expands row heights on <paramref name="sheetName"/> to fit multi-line (<c>\n</c>) and wrapped text cleanly.
    /// </summary>
    /// <param name="sheetName">Target worksheet name (case-insensitive).</param>
    /// <param name="minHeight">Minimum row height in points (defaults to <c>15.0</c>).</param>
    /// <param name="maxHeight">Maximum row height in points (defaults to <c>409.0</c>, Excel's upper limit).</param>
    /// <param name="shrinkToFit">When <see langword="false"/> (default), existing taller template rows are preserved; when <see langword="true"/>, rows may also shrink to fit.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook AutoFitRows(string sheetName, double minHeight = 15.0, double maxHeight = 409.0, bool shrinkToFit = false)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        return AutoFitRows(_workbook.GetWorksheet(sheetName), minHeight, maxHeight, shrinkToFit);
    }

    /// <summary>
    /// Replaces all literal occurrences of <paramref name="oldValue"/> with <paramref name="newValue"/> across all target worksheets,
    /// preserving rich-text run styles and isolating shared strings per cell.
    /// </summary>
    /// <param name="oldValue">Non-empty text to search for.</param>
    /// <param name="newValue">Replacement text (<see langword="null"/> is treated as empty string).</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook ReplaceText(string oldValue, string? newValue)
    {
        ArgumentException.ThrowIfNullOrEmpty(oldValue);
        string replacement = newValue ?? string.Empty;

        foreach (WorksheetDescriptor sheet in GetTargetWorksheets())
        {
            ReplaceTextInSheet(sheet, oldValue, replacement);
        }

        return this;
    }

    /// <summary>
    /// Replaces all literal occurrences of <paramref name="oldValue"/> with <paramref name="newValue"/> on the specified <paramref name="sheetName"/>.
    /// </summary>
    /// <param name="sheetName">Target worksheet name (case-insensitive).</param>
    /// <param name="oldValue">Non-empty text to search for.</param>
    /// <param name="newValue">Replacement text (<see langword="null"/> is treated as empty string).</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook ReplaceText(string sheetName, string oldValue, string? newValue)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        ArgumentException.ThrowIfNullOrEmpty(oldValue);

        WorksheetDescriptor sheet = _workbook.GetWorksheet(sheetName);
        ReplaceTextInSheet(sheet, oldValue, newValue ?? string.Empty);
        return this;
    }

    /// <summary>
    /// Saves the rendered workbook as an <c>.xlsx</c> file at <paramref name="outputPath"/>.
    /// </summary>
    /// <param name="outputPath">Destination file path.</param>
    public void ToExcel(string outputPath)
    {
        FlushChangesToPackage();
        _package.Save(outputPath, _options.CompressionLevel);
    }

    /// <summary>
    /// Writes the rendered <c>.xlsx</c> workbook into <paramref name="outputStream"/> without closing the stream.
    /// </summary>
    /// <param name="outputStream">Writable destination stream.</param>
    public void ToExcel(Stream outputStream)
    {
        FlushChangesToPackage();
        _package.Save(outputStream, _options.CompressionLevel);
    }

    /// <summary>
    /// Returns the rendered <c>.xlsx</c> workbook as an in-memory byte array.
    /// </summary>
    /// <returns>Complete <c>.xlsx</c> archive bytes.</returns>
    public byte[] ToExcelBytes()
    {
        FlushChangesToPackage();
        return _package.ToBytes(_options.CompressionLevel);
    }

    /// <summary>
    /// Renders the populated workbook directly into a PDF file at <paramref name="outputPath"/>,
    /// evaluating in-scope formulas in memory before layout so totals and computed columns are up to date.
    /// </summary>
    /// <param name="outputPath">Destination PDF file path.</param>
    /// <param name="options">Optional PDF export settings.</param>
    public void ToPdf(string outputPath, PdfExportOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);
        PdfDocument pdf = ToPdfDocument(options);
        pdf.Save(outputPath);
    }

    /// <summary>
    /// Renders the populated workbook directly into <paramref name="outputStream"/> as PDF bytes without closing the stream.
    /// </summary>
    /// <param name="outputStream">Writable destination stream.</param>
    /// <param name="options">Optional PDF export settings.</param>
    public void ToPdf(Stream outputStream, PdfExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(outputStream);
        PdfDocument pdf = ToPdfDocument(options);
        pdf.Save(outputStream);
    }

    /// <summary>
    /// Renders the populated workbook directly into an in-memory PDF byte array.
    /// </summary>
    /// <param name="options">Optional PDF export settings.</param>
    /// <returns>Complete ISO 32000 PDF bytes.</returns>
    public byte[] ToPdfBytes(PdfExportOptions? options = null)
        => ToPdfDocument(options).ToBytes();

    /// <summary>
    /// Builds a <see cref="PdfDocument"/> from the populated workbook for inspection or custom serialization.
    /// </summary>
    /// <param name="options">Optional PDF export settings.</param>
    /// <returns>The rendered <see cref="PdfDocument"/>.</returns>
    public PdfDocument ToPdfDocument(PdfExportOptions? options = null)
    {
        FlushChangesToPackage();
        return ExcelToPdfConverter.ConvertPackage(_package, options);
    }

    internal void BindModel(object? data)
    {
        List<RowShiftOperation> allShiftOps = [];

        foreach (WorksheetDescriptor sheet in GetTargetWorksheets())
        {
            XDocument sheetDoc = GetOrLoadSheetDoc(sheet);
            HashSet<XElement> processedTableRows = new(ReferenceEqualityComparer.Instance);

            List<RowShiftOperation> blockOps = MultiRowBlockRepeater.ExpandWorksheetBlocks(
                _package,
                sheet,
                sheetDoc,
                data,
                _options,
                _workbook.SharedStrings,
                _workbook.Styles,
                _styleComposer,
                processedTableRows,
                out bool blocksModified);

            if (blocksModified)
            {
                _dirtySheetParts.Add(sheet.PartPath);
                _valuesModified = true;
                _needsFlush = true;
                allShiftOps.AddRange(blockOps);
            }

            List<RowShiftOperation> sheetOps = TableRowRepeater.ExpandWorksheetTables(
                _package,
                sheet,
                sheetDoc,
                data,
                _options,
                _workbook.SharedStrings,
                _workbook.Styles,
                _styleComposer,
                processedTableRows,
                out bool tableModified);

            if (tableModified)
            {
                _dirtySheetParts.Add(sheet.PartPath);
                _valuesModified = true;
                _needsFlush = true;
                allShiftOps.AddRange(sheetOps);
            }

            BindScalarCellsInSheet(sheet, sheetDoc, data, processedTableRows);
        }

        if (allShiftOps.Count > 0)
        {
            Dictionary<string, XDocument> crossSheetDirty = new(StringComparer.OrdinalIgnoreCase);
            foreach (string partPath in _dirtySheetParts)
            {
                if (_loadedSheetDocs.TryGetValue(partPath, out XDocument? loaded))
                {
                    crossSheetDirty[partPath] = loaded;
                }
            }

            TableRowRepeater.ApplyWorkbookAndCrossSheetUpdates(
                _package,
                _workbook,
                crossSheetDirty,
                allShiftOps,
                _options.EmptyCollectionBehavior);

            foreach (KeyValuePair<string, XDocument> kvp in crossSheetDirty)
            {
                _loadedSheetDocs[kvp.Key] = kvp.Value;
                _dirtySheetParts.Add(kvp.Key);
                _needsFlush = true;
            }
        }
    }

    private RenderedWorkbook SetCell(CellAddress address, WorksheetDescriptor sheet, object? value, CellStyle? style)
    {
        WorksheetPatchBuffer patchBuffer = GetOrCreatePatchBuffer(sheet.PartPath);
        patchBuffer.SetCell(
            address.Row,
            address.Column,
            value,
            style,
            _workbook.SharedStrings,
            _styleComposer,
            _options.FormatCulture);

        _dirtySheetParts.Add(sheet.PartPath);
        _valuesModified = true;
        _needsFlush = true;
        return this;
    }

    private RenderedWorkbook SetRangeStyle(
        WorksheetDescriptor sheet,
        int startRow,
        int startColumn,
        int endRow,
        int endColumn,
        CellStyle style)
    {
        CellAddress start = new(Math.Min(startRow, endRow), Math.Min(startColumn, endColumn));
        CellAddress end = new(Math.Max(startRow, endRow), Math.Max(startColumn, endColumn));

        WorksheetPatchBuffer patchBuffer = GetOrCreatePatchBuffer(sheet.PartPath);
        patchBuffer.SetRangeStyle(start.Row, start.Column, end.Row, end.Column, style, _styleComposer);

        _dirtySheetParts.Add(sheet.PartPath);
        _needsFlush = true;
        return this;
    }

    private RenderedWorkbook SetColumnWidth(WorksheetDescriptor sheet, int column, double width)
    {
        if (column < 1 || column > CellAddress.MaxColumn)
        {
            throw new ArgumentOutOfRangeException(nameof(column), column, "Excel column must be between 1 and 16,384.");
        }

        if (!double.IsFinite(width) || width <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(width), width, "Column width must be a finite positive number.");
        }

        WorksheetPatchBuffer patchBuffer = GetOrCreatePatchBuffer(sheet.PartPath);
        patchBuffer.SetColumnWidth(column, width);
        _dirtySheetParts.Add(sheet.PartPath);
        _needsFlush = true;
        return this;
    }

    private RenderedWorkbook SetRowHeight(WorksheetDescriptor sheet, int row, double heightPoints)
    {
        if (row < 1 || row > CellAddress.MaxRow)
        {
            throw new ArgumentOutOfRangeException(nameof(row), row, "Excel row must be between 1 and 1,048,576.");
        }

        if (!double.IsFinite(heightPoints) || heightPoints <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(heightPoints), heightPoints, "Row height must be a finite positive number.");
        }

        WorksheetPatchBuffer patchBuffer = GetOrCreatePatchBuffer(sheet.PartPath);
        patchBuffer.SetRowHeight(row, heightPoints);
        _dirtySheetParts.Add(sheet.PartPath);
        _needsFlush = true;
        return this;
    }

    private RenderedWorkbook AddHorizontalPageBreak(WorksheetDescriptor sheet, int afterRow)
    {
        if (afterRow < 1 || afterRow > CellAddress.MaxRow)
        {
            throw new ArgumentOutOfRangeException(nameof(afterRow), afterRow, "Excel row must be between 1 and 1,048,576.");
        }

        WorksheetPatchBuffer patchBuffer = GetOrCreatePatchBuffer(sheet.PartPath);
        patchBuffer.AddHorizontalPageBreak(afterRow);
        _dirtySheetParts.Add(sheet.PartPath);
        _needsFlush = true;
        return this;
    }

    private RenderedWorkbook AutoFitColumns(WorksheetDescriptor sheet, double minWidth, double maxWidth)
    {
        if (!double.IsFinite(minWidth) || minWidth <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(minWidth), minWidth, "Minimum column width must be positive and finite.");
        }

        if (!double.IsFinite(maxWidth) || maxWidth < minWidth)
        {
            throw new ArgumentOutOfRangeException(nameof(maxWidth), maxWidth, "Maximum column width must be >= minWidth.");
        }

        XDocument sheetDoc = GetOrLoadSheetDoc(sheet);
        WorksheetPatchBuffer patchBuffer = GetOrCreatePatchBuffer(sheet.PartPath);
        WorksheetAutoFitter.AutoFitColumns(sheetDoc, patchBuffer, _workbook.SharedStrings, _styleComposer, minWidth, maxWidth);

        if (patchBuffer.ColumnWidths.Count > 0)
        {
            _dirtySheetParts.Add(sheet.PartPath);
            _needsFlush = true;
        }

        return this;
    }

    private RenderedWorkbook AutoFitRows(WorksheetDescriptor sheet, double minHeight, double maxHeight, bool shrinkToFit)
    {
        if (!double.IsFinite(minHeight) || minHeight <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(minHeight), minHeight, "Minimum row height must be positive and finite.");
        }

        if (!double.IsFinite(maxHeight) || maxHeight < minHeight)
        {
            throw new ArgumentOutOfRangeException(nameof(maxHeight), maxHeight, "Maximum row height must be >= minHeight.");
        }

        XDocument sheetDoc = GetOrLoadSheetDoc(sheet);
        WorksheetPatchBuffer patchBuffer = GetOrCreatePatchBuffer(sheet.PartPath);
        WorksheetAutoFitter.AutoFitRows(sheetDoc, patchBuffer, _workbook.SharedStrings, _styleComposer, minHeight, maxHeight, shrinkToFit);

        if (patchBuffer.MaxActiveRow > 0)
        {
            _dirtySheetParts.Add(sheet.PartPath);
            _needsFlush = true;
        }

        return this;
    }

    private void BindScalarCellsInSheet(
        WorksheetDescriptor sheet,
        XDocument doc,
        object? data,
        HashSet<XElement> skipRows)
    {
        XElement? root = doc.Root;
        if (root is null)
        {
            return;
        }

        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(root);
        XElement? sheetData = root.Element(ns + "sheetData");
        if (sheetData is null)
        {
            return;
        }

        bool sheetModified = false;
        foreach (XElement rowEl in sheetData.Elements(ns + "row"))
        {
            if (skipRows.Contains(rowEl))
            {
                continue;
            }

            foreach (XElement cellEl in rowEl.Elements(ns + "c"))
            {
                if (!TryReadTextItemFromCell(cellEl, ns, out SharedStringItem? sourceItem) || sourceItem is null)
                {
                    continue;
                }

                string logicalText = sourceItem.LogicalText;
                List<PlaceholderToken> tokens = PlaceholderParser.ParseTokens(logicalText, _options.AllowSmartMarkers);
                if (tokens.Count == 0)
                {
                    continue;
                }

                // Skip repeating-collection cells (e.g., {{Items.Description}} or {{Items.$index}});
                // Step 1.3 row repeater expands repeating rows prior to scalar cell binding.
                if (tokens.Any(t => DataBinder.IsRepeatingCollectionRoot(data, t.Path)))
                {
                    continue;
                }

                // Pure single-placeholder cell without formatter -> preserve native Excel Number/OADate/Bool type
                if (PlaceholderParser.IsSinglePurePlaceholder(logicalText, tokens))
                {
                    PlaceholderToken single = tokens[0];
                    if (TryResolveOrHandleMissing(data, single, out object? resolvedValue, out bool keepOriginal))
                    {
                        if (keepOriginal)
                        {
                            continue;
                        }

                        WorksheetMutator.WriteTypedValue(
                            cellEl,
                            resolvedValue,
                            _workbook.SharedStrings,
                            _workbook.Styles,
                            _styleComposer,
                            _options.FormatCulture);

                        sheetModified = true;
                        _valuesModified = true;
                    }

                    continue;
                }

                // Mixed-text, multi-placeholder, or formatted placeholder -> replace via Cross-Run RichTextReplacer
                List<(PlaceholderToken Token, string Replacement)> replacements = new(tokens.Count);
                foreach (PlaceholderToken token in tokens)
                {
                    if (!TryResolveOrHandleMissing(data, token, out object? rawVal, out bool keepOriginal))
                    {
                        continue;
                    }

                    if (keepOriginal)
                    {
                        continue;
                    }

                    string formattedText = FormatValueForText(rawVal, token);
                    replacements.Add((token, formattedText));
                }

                if (replacements.Count > 0)
                {
                    SharedStringItem updatedItem = RichTextReplacer.ReplacePlaceholders(sourceItem, replacements);
                    object valueToWrite = updatedItem.IsRichText ? updatedItem : updatedItem.LogicalText;

                    WorksheetMutator.WriteTypedValue(
                        cellEl,
                        valueToWrite,
                        _workbook.SharedStrings,
                        _workbook.Styles,
                        _styleComposer,
                        _options.FormatCulture);

                    sheetModified = true;
                    _valuesModified = true;
                }
            }
        }

        if (sheetModified)
        {
            _dirtySheetParts.Add(sheet.PartPath);
            _needsFlush = true;
        }
    }

    private void ReplaceTextInSheet(WorksheetDescriptor sheet, string oldValue, string newValue)
    {
        XDocument doc = GetOrLoadSheetDoc(sheet);
        XElement? root = doc.Root;
        bool modified = false;

        _patchBuffers.TryGetValue(sheet.PartPath, out WorksheetPatchBuffer? patchBuffer);

        if (root is not null)
        {
            XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(root);
            XElement? sheetData = root.Element(ns + "sheetData");
            if (sheetData is not null)
            {
                int fallbackRow = 1;
                foreach (XElement rowEl in sheetData.Elements(ns + "row"))
                {
                    string? rAttr = rowEl.Attribute("r")?.Value;
                    int rowNum = !string.IsNullOrEmpty(rAttr) &&
                                 int.TryParse(rAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedRow)
                        ? parsedRow
                        : fallbackRow;
                    fallbackRow = rowNum + 1;

                    RowPatchBuffer? patchRow = patchBuffer?.GetRowOrNull(rowNum);
                    int fallbackCol = 1;

                    foreach (XElement cellEl in rowEl.Elements(ns + "c"))
                    {
                        string? cAttr = cellEl.Attribute("r")?.Value;
                        int colNum = !string.IsNullOrEmpty(cAttr) && CellAddress.TryParse(cAttr, out CellAddress parsedAddr)
                            ? parsedAddr.Column
                            : fallbackCol;
                        fallbackCol = colNum + 1;

                        // Skip XML cell if SetCell already overwrote its value in WorksheetPatchBuffer
                        if (patchRow is not null &&
                            patchRow.TryGetCell(colNum, out CellPatch existingPatch) &&
                            existingPatch.Kind != CellPatchKind.StyleOnly)
                        {
                            continue;
                        }

                        if (!TryReadTextItemFromCell(cellEl, ns, out SharedStringItem? item) || item is null)
                        {
                            continue;
                        }

                        if (!item.LogicalText.Contains(oldValue, StringComparison.Ordinal))
                        {
                            continue;
                        }

                        SharedStringItem updated = RichTextReplacer.ReplaceLiteralText(item, oldValue, newValue);
                        object toWrite = updated.IsRichText ? updated : updated.LogicalText;
                        WorksheetMutator.WriteTypedValue(
                            cellEl,
                            toWrite,
                            _workbook.SharedStrings,
                            _workbook.Styles,
                            _styleComposer,
                            _options.FormatCulture);

                        modified = true;
                        _valuesModified = true;
                    }
                }
            }
        }

        if (patchBuffer is not null &&
            patchBuffer.ReplaceTextInSharedStrings(oldValue, newValue, _workbook.SharedStrings))
        {
            modified = true;
            _valuesModified = true;
        }

        if (modified)
        {
            _dirtySheetParts.Add(sheet.PartPath);
            _needsFlush = true;
        }
    }

    private bool TryReadTextItemFromCell(XElement cellEl, XNamespace ns, out SharedStringItem? item)
    {
        item = null;
        string? typeAttr = cellEl.Attribute("t")?.Value;

        if (string.Equals(typeAttr, "s", StringComparison.Ordinal))
        {
            string? rawIdx = cellEl.Element(ns + "v")?.Value;
            if (int.TryParse(rawIdx, NumberStyles.Integer, CultureInfo.InvariantCulture, out int sstIdx) &&
                sstIdx >= 0 && sstIdx < _workbook.SharedStrings.Count)
            {
                item = _workbook.SharedStrings[sstIdx];
                return true;
            }

            return false;
        }

        if (string.Equals(typeAttr, "inlineStr", StringComparison.Ordinal))
        {
            XElement? isEl = cellEl.Element(ns + "is");
            if (isEl is not null)
            {
                item = SharedStringItem.ParseElement(isEl);
                return true;
            }

            return false;
        }

        if (string.Equals(typeAttr, "str", StringComparison.Ordinal) && cellEl.Element(ns + "f") is null)
        {
            string? strVal = cellEl.Element(ns + "v")?.Value;
            if (strVal is not null)
            {
                item = SharedStringItem.FromPlainText(strVal);
                return true;
            }
        }

        return false;
    }

    private bool TryResolveOrHandleMissing(
        object? data,
        PlaceholderToken token,
        out object? resolvedValue,
        out bool keepOriginal)
    {
        keepOriginal = false;
        if (DataBinder.TryResolvePath(data, token.Path, out resolvedValue))
        {
            return true;
        }

        switch (_options.MissingPropertyBehavior)
        {
            case MissingPropertyBehavior.KeepPlaceholder:
                keepOriginal = true;
                return true;

            case MissingPropertyBehavior.Throw:
                throw new TemplateBindingException(
                    $"Placeholder '{token.RawToken}' could not resolve property path '{token.Path}'.");

            default:
                resolvedValue = null;
                return true;
        }
    }

    private string FormatValueForText(object? value, PlaceholderToken token)
    {
        if (token.HasFormatter)
        {
            if (!_options.TryGetFormatter(token.FormatterName!, out ITemplateFormatter? formatter) || formatter is null)
            {
                throw new TemplateBindingException(
                    $"Unknown template formatter '{token.FormatterName}' in placeholder '{token.RawToken}'.");
            }

            return formatter.Format(value, token.FormatterArgument, _options.FormatCulture);
        }

        if (value is null)
        {
            return string.Empty;
        }

        return value is IFormattable formattable
            ? formattable.ToString(null, _options.FormatCulture)
            : Convert.ToString(value, _options.FormatCulture) ?? string.Empty;
    }

    private IEnumerable<WorksheetDescriptor> GetTargetWorksheets()
    {
        if (_options.SheetNames is null || _options.SheetNames.Count == 0)
        {
            return _workbook.Worksheets;
        }

        HashSet<string> allowed = new(_options.SheetNames, StringComparer.OrdinalIgnoreCase);
        return _workbook.Worksheets.Where(w => allowed.Contains(w.Name));
    }

    private XDocument GetOrLoadSheetDoc(WorksheetDescriptor sheet)
    {
        if (_loadedSheetDocs.TryGetValue(sheet.PartPath, out XDocument? cached))
        {
            return cached;
        }

        XDocument loaded = _package.LoadPartXml(sheet.PartPath, preserveWhitespace: true)
            ?? throw new InvalidDataException($"Worksheet part '{sheet.PartPath}' was not found.");
        _loadedSheetDocs[sheet.PartPath] = loaded;
        return loaded;
    }

    private WorksheetPatchBuffer GetOrCreatePatchBuffer(string sheetPartPath)
    {
        if (!_patchBuffers.TryGetValue(sheetPartPath, out WorksheetPatchBuffer? buffer))
        {
            buffer = new WorksheetPatchBuffer();
            _patchBuffers[sheetPartPath] = buffer;
        }

        return buffer;
    }

    private string ResolveStylesPartPath()
    {
        string relsPath = XlsxPackage.GetRelsPathForPart(_workbook.WorkbookPartPath);
        Dictionary<string, (string Type, string TargetPartPath)> rels = WorkbookStructure.LoadRelationships(_package, relsPath);
        foreach ((string type, string target) in rels.Values)
        {
            if (OpenXmlNamespaces.IsOfficeRelationshipType(type, "styles"))
            {
                return target;
            }
        }

        return StyleSheetInfo.DefaultPartPath;
    }

    private void FlushChangesToPackage()
    {
        if (!_needsFlush)
        {
            return;
        }

        foreach (string partPath in _dirtySheetParts)
        {
            if (!_loadedSheetDocs.TryGetValue(partPath, out XDocument? sheetDoc))
            {
                sheetDoc = _package.LoadPartXml(partPath, preserveWhitespace: true)
                    ?? throw new InvalidDataException($"Worksheet part '{partPath}' was not found.");
                _loadedSheetDocs[partPath] = sheetDoc;
            }

            _patchBuffers.TryGetValue(partPath, out WorksheetPatchBuffer? patchBuffer);
            byte[] xmlBytes = WorksheetStreamingSerializer.Serialize(
                sheetDoc,
                patchBuffer,
                _workbook.Styles,
                _styleComposer,
                clearStaleFormulaCaches: _valuesModified);
            _package.SetPartBytes(partPath, xmlBytes);
        }

        if (_styleComposer.IsModified)
        {
            _styleComposer.EnsureDefaultWorkbookStylesRegistered(_package, _stylesPartPath, _workbook.WorkbookPartPath);
        }

        if (_valuesModified)
        {
            _workbook.SharedStrings.SaveToPackage(_package, _workbook.SharedStringsPartPath, _workbook.WorkbookPartPath);
            WorksheetMutator.RemoveCalculationChain(_package, _workbook.WorkbookPartPath);

            XDocument? workbookDoc = _package.LoadPartXml(_workbook.WorkbookPartPath);
            if (workbookDoc is not null)
            {
                WorksheetMutator.EnableFullCalcOnLoad(workbookDoc);
                _package.SetPartXml(_workbook.WorkbookPartPath, workbookDoc);
            }
        }

        _needsFlush = false;
    }
}
