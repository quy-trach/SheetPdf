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
/// text replacements (<see cref="ReplaceText(string, string?)"/>), and binary <c>.xlsx</c> output.
/// </summary>
public sealed class RenderedWorkbook
{
    private readonly XlsxPackage _package;
    private readonly TemplateOptions _options;
    private readonly WorkbookStructure _workbook;
    private readonly Dictionary<string, XDocument> _dirtySheetDocs = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<int, int> _derivedDateStyles = [];
    private readonly string _stylesPartPath;
    private readonly XDocument? _stylesDoc;
    private bool _stylesDirty;
    private bool _valuesModified;

    internal RenderedWorkbook(XlsxPackage package, TemplateOptions options)
    {
        _package = package;
        _options = options;
        _workbook = WorkbookStructure.Load(package);
        _stylesPartPath = ResolveStylesPartPath();
        _stylesDoc = _package.LoadPartXml(_stylesPartPath);
    }

    /// <summary>
    /// Writes a typed value directly to <paramref name="cellAddress"/> on the first worksheet while preserving cell styling.
    /// </summary>
    /// <param name="cellAddress">A1 cell coordinate (e.g., <c>B2</c>).</param>
    /// <param name="value">Value to write (<see cref="string"/>, numbers, <see cref="DateTime"/>, <see cref="DateOnly"/>, <see cref="bool"/>, or <see langword="null"/>).</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetCell(string cellAddress, object? value) =>
        SetCell(CellAddress.Parse(cellAddress), _workbook.GetWorksheet(), value);

    /// <summary>
    /// Writes a typed value directly to the 1-based <paramref name="row"/> and <paramref name="column"/> on the first worksheet.
    /// </summary>
    /// <param name="row">1-based row index.</param>
    /// <param name="column">1-based column index.</param>
    /// <param name="value">Value to write.</param>
    /// <returns>This <see cref="RenderedWorkbook"/> instance for fluent chaining.</returns>
    public RenderedWorkbook SetCell(int row, int column, object? value) =>
        SetCell(new CellAddress(row, column), _workbook.GetWorksheet(), value);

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
        return SetCell(CellAddress.Parse(cellAddress), _workbook.GetWorksheet(sheetName), value);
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
        return SetCell(new CellAddress(row, column), _workbook.GetWorksheet(sheetName), value);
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
        _package.Save(outputPath);
    }

    /// <summary>
    /// Writes the rendered <c>.xlsx</c> workbook into <paramref name="outputStream"/> without closing the stream.
    /// </summary>
    /// <param name="outputStream">Writable destination stream.</param>
    public void ToExcel(Stream outputStream)
    {
        FlushChangesToPackage();
        _package.Save(outputStream);
    }

    /// <summary>
    /// Returns the rendered <c>.xlsx</c> workbook as an in-memory byte array.
    /// </summary>
    /// <returns>Complete <c>.xlsx</c> archive bytes.</returns>
    public byte[] ToExcelBytes()
    {
        FlushChangesToPackage();
        return _package.ToBytes();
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
            List<RowShiftOperation> sheetOps = TableRowRepeater.ExpandWorksheetTables(
                _package,
                sheet,
                sheetDoc,
                data,
                _options,
                _workbook.SharedStrings,
                _workbook.Styles,
                _stylesDoc,
                _derivedDateStyles,
                processedTableRows,
                ref _stylesDirty,
                out bool tableModified);

            if (tableModified)
            {
                _dirtySheetDocs[sheet.PartPath] = sheetDoc;
                _valuesModified = true;
                allShiftOps.AddRange(sheetOps);
            }

            BindScalarCellsInSheet(sheet, sheetDoc, data, processedTableRows);
        }

        if (allShiftOps.Count > 0)
        {
            TableRowRepeater.ApplyWorkbookAndCrossSheetUpdates(
                _package,
                _workbook,
                _dirtySheetDocs,
                allShiftOps,
                _options.EmptyCollectionBehavior);
        }
    }

    private RenderedWorkbook SetCell(CellAddress address, WorksheetDescriptor sheet, object? value)
    {
        XDocument doc = GetOrLoadSheetDoc(sheet);
        XElement root = doc.Root ?? throw new InvalidDataException($"Worksheet '{sheet.Name}' has no XML root.");
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(root);

        XElement sheetData = WorksheetMutator.GetOrCreateSheetData(root, ns);
        XElement cellEl = WorksheetMutator.GetOrCreateCell(sheetData, address, ns);
        WorksheetMutator.WriteTypedValue(
            cellEl,
            value,
            _workbook.SharedStrings,
            _workbook.Styles,
            _stylesDoc,
            _derivedDateStyles,
            ref _stylesDirty,
            _options.FormatCulture);

        WorksheetMutator.ExpandDimensionIfNeeded(root, address, ns);
        _dirtySheetDocs[sheet.PartPath] = doc;
        _valuesModified = true;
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
                            _stylesDoc,
                            _derivedDateStyles,
                            ref _stylesDirty,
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
                        _stylesDoc,
                        _derivedDateStyles,
                        ref _stylesDirty,
                        _options.FormatCulture);

                    sheetModified = true;
                    _valuesModified = true;
                }
            }
        }

        if (sheetModified)
        {
            _dirtySheetDocs[sheet.PartPath] = doc;
        }
    }

    private void ReplaceTextInSheet(WorksheetDescriptor sheet, string oldValue, string newValue)
    {
        XDocument doc = GetOrLoadSheetDoc(sheet);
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

        bool modified = false;
        foreach (XElement rowEl in sheetData.Elements(ns + "row"))
        {
            foreach (XElement cellEl in rowEl.Elements(ns + "c"))
            {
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
                    _stylesDoc,
                    _derivedDateStyles,
                    ref _stylesDirty,
                    _options.FormatCulture);

                modified = true;
                _valuesModified = true;
            }
        }

        if (modified)
        {
            _dirtySheetDocs[sheet.PartPath] = doc;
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
        if (_dirtySheetDocs.TryGetValue(sheet.PartPath, out XDocument? cached))
        {
            return cached;
        }

        XDocument loaded = _package.LoadPartXml(sheet.PartPath, preserveWhitespace: true)
            ?? throw new InvalidDataException($"Worksheet part '{sheet.PartPath}' was not found.");
        return loaded;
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
        foreach (KeyValuePair<string, XDocument> kvp in _dirtySheetDocs)
        {
            if (_valuesModified && kvp.Value.Root is not null)
            {
                XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(kvp.Value.Root);
                XElement? sheetData = kvp.Value.Root.Element(ns + "sheetData");
                if (sheetData is not null)
                {
                    WorksheetMutator.ClearStaleFormulaCaches(sheetData, ns);
                }
            }

            _package.SetPartXml(kvp.Key, kvp.Value);
        }

        if (_stylesDirty && _stylesDoc is not null)
        {
            _package.SetPartXml(_stylesPartPath, _stylesDoc);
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
    }
}
