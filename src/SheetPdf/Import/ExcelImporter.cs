using System.Collections.Concurrent;
using System.ComponentModel.DataAnnotations;
using System.Globalization;
using System.Reflection;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf;

/// <summary>
/// Reads OpenXML (<c>.xlsx</c>) worksheets into strongly-typed records or POCOs with multi-row header support,
/// template header validation, leading-zero string preservation, dual OADate/string date parsing,
/// and non-throwing cell-level error diagnostics.
/// </summary>
public static class ExcelImporter
{
    private static readonly ConcurrentDictionary<Type, IReadOnlyList<ImportPropertyDescriptor>> PropertyMetadataCache = new();

    private static readonly string[] BuiltInDateFormats =
    [
        "yyyy/MM/dd",
        "yyyy/M/d",
        "yyyy-MM-dd",
        "yyyy-M-d",
        "yyyy.MM.dd",
        "dd/MM/yyyy",
        "d/M/yyyy",
        "dd-MM-yyyy",
        "d-M-yyyy",
        "yyyy/MM/dd HH:mm",
        "yyyy/MM/dd HH:mm:ss",
        "yyyy-MM-dd HH:mm",
        "yyyy-MM-dd HH:mm:ss",
        "yyyy-MM-ddTHH:mm:ss",
        "yyyy-MM-ddTHH:mm:ssZ",
        "dd/MM/yyyy HH:mm",
        "dd/MM/yyyy HH:mm:ss",
        "yyyyMMdd"
    ];

    /// <summary>
    /// Reads rows from an <c>.xlsx</c> file at <paramref name="filePath"/> into <see cref="ImportResult{T}"/>.
    /// </summary>
    /// <typeparam name="T">Target row model type with a public parameterless constructor.</typeparam>
    /// <param name="filePath">Path to the <c>.xlsx</c> file.</param>
    /// <param name="options">Optional import configuration.</param>
    /// <returns>An <see cref="ImportResult{T}"/> containing valid rows and structured cell errors.</returns>
    public static ImportResult<T> Read<T>(string filePath, ExcelImportOptions? options = null)
        where T : new()
    {
        ExcelImportOptions effective = options ?? new ExcelImportOptions();
        ValidateOptions(effective);
        XlsxPackage package = XlsxPackage.Load(filePath, effective.MaxDecompressedBytes);
        return ReadCore<T>(package, effective);
    }

    /// <summary>
    /// Reads rows from an <c>.xlsx</c> <paramref name="stream"/> into <see cref="ImportResult{T}"/>.
    /// </summary>
    /// <typeparam name="T">Target row model type with a public parameterless constructor.</typeparam>
    /// <param name="stream">Readable stream containing the <c>.xlsx</c> archive.</param>
    /// <param name="options">Optional import configuration.</param>
    /// <returns>An <see cref="ImportResult{T}"/> containing valid rows and structured cell errors.</returns>
    public static ImportResult<T> Read<T>(Stream stream, ExcelImportOptions? options = null)
        where T : new()
    {
        ExcelImportOptions effective = options ?? new ExcelImportOptions();
        ValidateOptions(effective);
        XlsxPackage package = XlsxPackage.Load(stream, effective.MaxDecompressedBytes);
        return ReadCore<T>(package, effective);
    }

    /// <summary>
    /// Reads rows from an in-memory <c>.xlsx</c> byte array into <see cref="ImportResult{T}"/>.
    /// </summary>
    /// <typeparam name="T">Target row model type with a public parameterless constructor.</typeparam>
    /// <param name="bytes">Byte array containing the <c>.xlsx</c> archive.</param>
    /// <param name="options">Optional import configuration.</param>
    /// <returns>An <see cref="ImportResult{T}"/> containing valid rows and structured cell errors.</returns>
    public static ImportResult<T> Read<T>(byte[] bytes, ExcelImportOptions? options = null)
        where T : new()
    {
        ExcelImportOptions effective = options ?? new ExcelImportOptions();
        ValidateOptions(effective);
        XlsxPackage package = XlsxPackage.Load(bytes, effective.MaxDecompressedBytes);
        return ReadCore<T>(package, effective);
    }

    private static void ValidateOptions(ExcelImportOptions options)
    {
        if (options.HeaderRow < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(options), options.HeaderRow, "HeaderRow must be >= 0.");
        }

        if (options.DataStartRow.HasValue && options.DataStartRow.Value < 1)
        {
            throw new ArgumentOutOfRangeException(nameof(options), options.DataStartRow.Value, "DataStartRow must be >= 1.");
        }

        if (options.SheetIndex < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(options), options.SheetIndex, "SheetIndex must be >= 0.");
        }

        if (options.MaxRows < 1)
        {
            throw new ArgumentOutOfRangeException(nameof(options), options.MaxRows, "MaxRows must be >= 1.");
        }
    }

    private static ImportResult<T> ReadCore<T>(XlsxPackage package, ExcelImportOptions options)
        where T : new()
    {
        WorkbookStructure workbook = WorkbookStructure.Load(package);
        WorksheetDescriptor sheet = workbook.GetWorksheet(options.SheetName, options.SheetIndex);

        int headerRow = options.HeaderRow;
        int dataStartRow = options.DataStartRow ?? Math.Max(1, headerRow + 1);

        SortedDictionary<int, Dictionary<int, ParsedCell>> rowsByNumber = ReadRowsGrouped(workbook, sheet, headerRow, dataStartRow);
        Dictionary<int, string> actualHeadersByColumn = ExtractHeaderMap(rowsByNumber, headerRow);

        List<ImportCellError> errors = [];

        // 1. Optional template / expected header validation
        if (!ValidateHeaders(actualHeadersByColumn, options, headerRow, errors))
        {
            return new ImportResult<T>([], errors, totalRowsRead: 0, headerMismatch: true);
        }

        // 2. Bind target type properties to worksheet column indexes
        IReadOnlyList<ImportPropertyDescriptor> descriptors = PropertyMetadataCache.GetOrAdd(typeof(T), BuildPropertyDescriptors);
        List<BoundColumn> boundColumns = BindColumnsToProperties(descriptors, actualHeadersByColumn, headerRow, errors);
        if (errors.Count > 0)
        {
            return new ImportResult<T>([], errors, totalRowsRead: 0, headerMismatch: true);
        }

        if (descriptors.Count > 0 && boundColumns.Count == 0)
        {
            int checkRow = Math.Max(1, headerRow);
            errors.Add(new ImportCellError(
                checkRow,
                typeof(T).Name,
                new CellAddress(checkRow, 1).ToRelativeString(),
                null,
                $"None of the columns on header row {checkRow.ToString(CultureInfo.InvariantCulture)} matched any mapped property of '{typeof(T).Name}'."));
            return new ImportResult<T>([], errors, totalRowsRead: 0, headerMismatch: true);
        }

        // 3. Parse data rows >= dataStartRow
        List<T> validRows = [];
        int totalRowsRead = 0;
        CultureInfo culture = options.Culture ?? CultureInfo.InvariantCulture;

        foreach ((int rowNumber, Dictionary<int, ParsedCell> rowCells) in rowsByNumber)
        {
            if (rowNumber < dataStartRow)
            {
                continue;
            }

            if (options.SkipBlankRows && IsRowCompletelyBlank(rowCells))
            {
                continue;
            }

            totalRowsRead++;
            if (totalRowsRead > options.MaxRows)
            {
                throw new InvalidDataException(
                    $"Worksheet '{sheet.Name}' exceeds the configured MaxRows limit ({options.MaxRows.ToString(CultureInfo.InvariantCulture)}).");
            }

            T instance = new();
            bool rowValid = true;

            foreach (BoundColumn col in boundColumns)
            {
                rowCells.TryGetValue(col.ColumnIndex, out ParsedCell? cell);
                string cellAddrText = new CellAddress(rowNumber, col.ColumnIndex).ToRelativeString();

                if (IsCellEmpty(cell))
                {
                    if (col.Descriptor.IsRequired)
                    {
                        errors.Add(new ImportCellError(
                            rowNumber,
                            col.DisplayColumnName,
                            cellAddrText,
                            null,
                            $"Required column '{col.DisplayColumnName}' cannot be empty."));
                        rowValid = false;
                        continue;
                    }

                    if (col.Descriptor.IsNonNullableValueType)
                    {
                        errors.Add(new ImportCellError(
                            rowNumber,
                            col.DisplayColumnName,
                            cellAddrText,
                            null,
                            $"Empty value is not valid for non-nullable property '{col.Descriptor.Property.Name}' ({col.Descriptor.UnderlyingType.Name})."));
                        rowValid = false;
                        continue;
                    }

                    if (col.Descriptor.IsNullableValueType)
                    {
                        col.Descriptor.Property.SetValue(instance, null);
                    }

                    continue;
                }

                if (!TryConvertCellValue(cell!, col.Descriptor, options, culture, out object? converted, out string? errorMessage))
                {
                    errors.Add(new ImportCellError(
                        rowNumber,
                        col.DisplayColumnName,
                        cellAddrText,
                        GetDiagnosticRawValue(cell!),
                        errorMessage ?? $"Cannot convert value to {col.Descriptor.UnderlyingType.Name}."));
                    rowValid = false;
                    continue;
                }

                col.Descriptor.Property.SetValue(instance, converted);
            }

            if (rowValid)
            {
                validRows.Add(instance);
            }
        }

        return new ImportResult<T>(validRows, errors, totalRowsRead, headerMismatch: false);
    }

    private static SortedDictionary<int, Dictionary<int, ParsedCell>> ReadRowsGrouped(
        WorkbookStructure workbook,
        WorksheetDescriptor worksheet,
        int headerRow,
        int dataStartRow)
    {
        XDocument sheetDoc = workbook.Package.LoadPartXml(worksheet.PartPath, preserveWhitespace: true)
            ?? throw new InvalidDataException($"Worksheet part '{worksheet.PartPath}' was not found.");

        SortedDictionary<int, Dictionary<int, ParsedCell>> result = [];
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(sheetDoc.Root);
        XElement? sheetData = sheetDoc.Root?.Element(ns + "sheetData");
        if (sheetData is null)
        {
            return result;
        }

        int fallbackRow = 0;
        foreach (XElement rowEl in sheetData.Elements(ns + "row"))
        {
            string? rowAttr = rowEl.Attribute("r")?.Value;
            int rowNumber = int.TryParse(rowAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedRow)
                ? parsedRow
                : fallbackRow + 1;
            fallbackRow = rowNumber;

            if (rowNumber != headerRow && rowNumber < dataStartRow)
            {
                continue;
            }

            if (!result.TryGetValue(rowNumber, out Dictionary<int, ParsedCell>? rowMap))
            {
                rowMap = [];
                result[rowNumber] = rowMap;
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
                    address = new CellAddress(rowNumber, fallbackCol);
                }

                rowMap[address.Column] = workbook.ParseCellElement(cEl, address);
            }
        }

        return result;
    }

    private static Dictionary<int, string> ExtractHeaderMap(
        SortedDictionary<int, Dictionary<int, ParsedCell>> rowsByNumber,
        int headerRow)
    {
        Dictionary<int, string> headers = [];
        if (headerRow <= 0 || !rowsByNumber.TryGetValue(headerRow, out Dictionary<int, ParsedCell>? headerCells))
        {
            return headers;
        }

        foreach ((int col, ParsedCell cell) in headerCells)
        {
            string normalized = NormalizeHeaderText(cell.RawText);
            if (!string.IsNullOrEmpty(normalized))
            {
                headers[col] = normalized;
            }
        }

        return headers;
    }

    private static bool ValidateHeaders(
        Dictionary<int, string> actualHeaders,
        ExcelImportOptions options,
        int headerRow,
        List<ImportCellError> errors)
    {
        int checkRow = Math.Max(1, headerRow);

        // 1. Validate against reference template .xlsx (filePath or byte[])
        XlsxPackage? templatePkg = null;
        if (!string.IsNullOrWhiteSpace(options.TemplatePathForHeaderValidation))
        {
            templatePkg = XlsxPackage.Load(options.TemplatePathForHeaderValidation, options.MaxDecompressedBytes);
        }
        else if (options.TemplateBytesForHeaderValidation is not null)
        {
            templatePkg = XlsxPackage.Load(options.TemplateBytesForHeaderValidation, options.MaxDecompressedBytes);
        }

        if (templatePkg is not null)
        {
            if (headerRow <= 0)
            {
                throw new InvalidOperationException("HeaderRow must be >= 1 when validating headers against a template.");
            }

            WorkbookStructure templateWb = WorkbookStructure.Load(templatePkg);
            WorksheetDescriptor templateSheet = templateWb.GetWorksheet(options.SheetName, options.SheetIndex);
            SortedDictionary<int, Dictionary<int, ParsedCell>> templateRows = ReadRowsGrouped(
                templateWb,
                templateSheet,
                headerRow,
                dataStartRow: int.MaxValue);

            Dictionary<int, string> expectedByCol = ExtractHeaderMap(templateRows, headerRow);

            foreach ((int col, string expectedHeader) in expectedByCol.OrderBy(k => k.Key))
            {
                actualHeaders.TryGetValue(col, out string? actualHeader);
                if (!string.Equals(expectedHeader, actualHeader, StringComparison.OrdinalIgnoreCase))
                {
                    string addr = new CellAddress(checkRow, col).ToRelativeString();
                    string foundDesc = string.IsNullOrEmpty(actualHeader) ? "<empty>" : $"'{actualHeader}'";
                    errors.Add(new ImportCellError(
                        checkRow,
                        expectedHeader,
                        addr,
                        actualHeader,
                        $"Header mismatch at {addr}: expected '{expectedHeader}' from template, but found {foundDesc}."));
                }
            }
        }

        // 2. Validate against explicit ExpectedHeaders list
        if (options.ExpectedHeaders is { Count: > 0 })
        {
            HashSet<string> actualSet = new(actualHeaders.Values, StringComparer.OrdinalIgnoreCase);
            foreach (string requiredHeader in options.ExpectedHeaders)
            {
                string cleanExpected = NormalizeHeaderText(requiredHeader);
                if (!string.IsNullOrEmpty(cleanExpected) && !actualSet.Contains(cleanExpected))
                {
                    string addr = new CellAddress(checkRow, 1).ToRelativeString();
                    errors.Add(new ImportCellError(
                        checkRow,
                        cleanExpected,
                        addr,
                        null,
                        $"Expected header column '{cleanExpected}' was not found on header row {checkRow.ToString(CultureInfo.InvariantCulture)}."));
                }
            }
        }

        return errors.Count == 0;
    }

    private static List<BoundColumn> BindColumnsToProperties(
        IReadOnlyList<ImportPropertyDescriptor> descriptors,
        Dictionary<int, string> actualHeadersByColumn,
        int headerRow,
        List<ImportCellError> errors)
    {
        Dictionary<string, int> columnByHeaderName = new(StringComparer.OrdinalIgnoreCase);
        foreach ((int col, string headerName) in actualHeadersByColumn.OrderBy(k => k.Key))
        {
            columnByHeaderName.TryAdd(headerName, col);
        }

        List<BoundColumn> bound = [];
        int checkRow = Math.Max(1, headerRow);

        foreach (ImportPropertyDescriptor desc in descriptors)
        {
            if (desc.ExplicitColumnIndex > 0)
            {
                string colLabel = actualHeadersByColumn.TryGetValue(desc.ExplicitColumnIndex, out string? hdr)
                    ? hdr
                    : desc.ExpectedHeaderName;
                bound.Add(new BoundColumn(desc.ExplicitColumnIndex, colLabel, desc));
                continue;
            }

            if (columnByHeaderName.TryGetValue(desc.ExpectedHeaderName, out int matchedCol))
            {
                bound.Add(new BoundColumn(matchedCol, actualHeadersByColumn[matchedCol], desc));
                continue;
            }

            // If a required column is completely absent from the header row, report a header error
            if (desc.IsRequired)
            {
                string addr = new CellAddress(checkRow, 1).ToRelativeString();
                errors.Add(new ImportCellError(
                    checkRow,
                    desc.ExpectedHeaderName,
                    addr,
                    null,
                    $"Required column '{desc.ExpectedHeaderName}' was not found on header row {checkRow.ToString(CultureInfo.InvariantCulture)}."));
            }
        }

        return bound;
    }

    private static bool TryConvertCellValue(
        ParsedCell cell,
        ImportPropertyDescriptor descriptor,
        ExcelImportOptions options,
        CultureInfo culture,
        out object? converted,
        out string? errorMessage)
    {
        converted = null;
        errorMessage = null;

        if (cell.Kind == OpenXmlCellKind.Error)
        {
            errorMessage = $"Cell contains Excel formula error '{cell.RawText}'.";
            return false;
        }

        Type targetType = descriptor.UnderlyingType;

        // 1. String — strictly preserve leading zeros ("00123", "0800") and format non-string cells without scientific float noise
        if (targetType == typeof(string))
        {
            string str = ExtractExactString(cell);
            converted = options.TrimStrings ? str.Trim() : str;

            if (descriptor.IsRequired && string.IsNullOrWhiteSpace((string)converted))
            {
                errorMessage = $"Required column '{descriptor.ExpectedHeaderName}' cannot be whitespace.";
                return false;
            }

            return true;
        }

        // 2. DateTime / DateOnly / DateTimeOffset
        if (targetType == typeof(DateTime) || targetType == typeof(DateOnly) || targetType == typeof(DateTimeOffset))
        {
            if (!TryParseDateCell(cell, descriptor.ExplicitDateFormat, options.DateFormats, culture, out DateTime parsedDt))
            {
                errorMessage = $"Value '{GetDiagnosticRawValue(cell)}' is not a valid date.";
                return false;
            }

            if (targetType == typeof(DateOnly))
            {
                converted = DateOnly.FromDateTime(parsedDt);
            }
            else if (targetType == typeof(DateTimeOffset))
            {
                converted = new DateTimeOffset(parsedDt);
            }
            else
            {
                converted = parsedDt;
            }

            return true;
        }

        // 3. TimeOnly / TimeSpan
        if (targetType == typeof(TimeOnly))
        {
            if (!TryParseTimeOnlyCell(cell, descriptor.ExplicitDateFormat, culture, out TimeOnly parsedTime))
            {
                errorMessage = $"Value '{GetDiagnosticRawValue(cell)}' is not a valid time.";
                return false;
            }

            converted = parsedTime;
            return true;
        }

        if (targetType == typeof(TimeSpan))
        {
            if (!TryParseTimeSpanCell(cell, descriptor.ExplicitDateFormat, culture, out TimeSpan parsedTs))
            {
                errorMessage = $"Value '{GetDiagnosticRawValue(cell)}' is not a valid time.";
                return false;
            }

            converted = parsedTs;
            return true;
        }

        // 4. Boolean
        if (targetType == typeof(bool))
        {
            if (TryParseBooleanCell(cell, out bool boolVal))
            {
                converted = boolVal;
                return true;
            }

            errorMessage = $"Value '{GetDiagnosticRawValue(cell)}' is not a valid boolean.";
            return false;
        }

        // 5. Guid
        if (targetType == typeof(Guid))
        {
            if (Guid.TryParse(cell.RawText.AsSpan().Trim(), out Guid guidVal))
            {
                converted = guidVal;
                return true;
            }

            errorMessage = $"Value '{GetDiagnosticRawValue(cell)}' is not a valid GUID.";
            return false;
        }

        // 6. Enum
        if (targetType.IsEnum)
        {
            string trimmed = cell.RawText.Trim();
            if (Enum.TryParse(targetType, trimmed, ignoreCase: true, out object? enumVal) &&
                enumVal is not null &&
                (targetType.IsDefined(typeof(FlagsAttribute), inherit: false) || Enum.IsDefined(targetType, enumVal)))
            {
                converted = enumVal;
                return true;
            }

            errorMessage = $"Value '{GetDiagnosticRawValue(cell)}' is not a valid '{targetType.Name}' enum value.";
            return false;
        }

        // 7. Numeric types (decimal, double, float, int, long, short, byte, etc.)
        if (TryParseNumericCell(cell, targetType, culture, out converted))
        {
            return true;
        }

        errorMessage = $"Value '{GetDiagnosticRawValue(cell)}' is not a valid {targetType.Name}.";
        return false;
    }

    private static string ExtractExactString(ParsedCell cell)
    {
        switch (cell.Kind)
        {
            case OpenXmlCellKind.Text:
            case OpenXmlCellKind.Boolean:
                return cell.RawText;

            case OpenXmlCellKind.DateTime when cell.DateTimeValue.HasValue:
            {
                DateTime dt = cell.DateTimeValue.Value;
                return dt.TimeOfDay == TimeSpan.Zero
                    ? dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                    : dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            }

            case OpenXmlCellKind.Number when cell.NumericValue.HasValue:
            {
                double num = cell.NumericValue.Value;
                if (num is >= (double)decimal.MinValue and <= (double)decimal.MaxValue &&
                    !double.IsNaN(num) &&
                    !double.IsInfinity(num))
                {
                    return ((decimal)num).ToString(CultureInfo.InvariantCulture);
                }

                return num.ToString("G17", CultureInfo.InvariantCulture);
            }

            default:
                return cell.RawText;
        }
    }

    private static bool TryParseDateCell(
        ParsedCell cell,
        string? columnDateFormat,
        IReadOnlyList<string>? customDateFormats,
        CultureInfo culture,
        out DateTime result)
    {
        if (cell.Kind == OpenXmlCellKind.DateTime && cell.DateTimeValue.HasValue)
        {
            result = cell.DateTimeValue.Value;
            return true;
        }

        // Handle OADate serial numbers stored in cells whose formatting was reset to General
        if (cell.Kind == OpenXmlCellKind.Number && cell.NumericValue.HasValue)
        {
            double serial = cell.NumericValue.Value;
            if (serial is >= 1.0 and < 2958466.0)
            {
                result = DateTime.FromOADate(serial);
                return true;
            }

            // Fallback: 8-digit integer date such as 20261225
            if (serial is >= 19000101.0 and <= 99991231.0 && Math.Truncate(serial) == serial)
            {
                string eightDigits = ((int)serial).ToString("00000000", CultureInfo.InvariantCulture);
                if (DateTime.TryParseExact(eightDigits, "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out result))
                {
                    return true;
                }
            }
        }

        string text = cell.RawText.Trim();
        if (string.IsNullOrEmpty(text))
        {
            result = default;
            return false;
        }

        if (!string.IsNullOrWhiteSpace(columnDateFormat) &&
            (DateTime.TryParseExact(text, columnDateFormat, culture, DateTimeStyles.AllowWhiteSpaces, out result) ||
             DateTime.TryParseExact(text, columnDateFormat, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out result)))
        {
            return true;
        }

        if (customDateFormats is { Count: > 0 })
        {
            foreach (string fmt in customDateFormats)
            {
                if (!string.IsNullOrWhiteSpace(fmt) &&
                    (DateTime.TryParseExact(text, fmt, culture, DateTimeStyles.AllowWhiteSpaces, out result) ||
                     DateTime.TryParseExact(text, fmt, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out result)))
                {
                    return true;
                }
            }
        }

        if (DateTime.TryParseExact(
                text,
                BuiltInDateFormats,
                CultureInfo.InvariantCulture,
                DateTimeStyles.AllowWhiteSpaces,
                out result))
        {
            return true;
        }

        // Numeric OADate typed as plain text? No — avoid turning "123" text into 1900-05-02 accidentally; try culture DateTime parse last
        return DateTime.TryParse(text, culture, DateTimeStyles.AllowWhiteSpaces, out result);
    }

    private static bool TryParseTimeOnlyCell(
        ParsedCell cell,
        string? columnTimeFormat,
        CultureInfo culture,
        out TimeOnly result)
    {
        if (cell.Kind == OpenXmlCellKind.DateTime && cell.DateTimeValue.HasValue)
        {
            result = TimeOnly.FromDateTime(cell.DateTimeValue.Value);
            return true;
        }

        // Excel stores pure times as a fractional day in [0.0, 1.0)
        if (cell.Kind == OpenXmlCellKind.Number && cell.NumericValue.HasValue)
        {
            double frac = cell.NumericValue.Value;
            if (frac is >= 0.0 and < 1.0)
            {
                result = TimeOnly.FromTimeSpan(TimeSpan.FromDays(frac));
                return true;
            }

            result = default;
            return false;
        }

        string text = cell.RawText.Trim();
        if (string.IsNullOrEmpty(text))
        {
            result = default;
            return false;
        }

        if (!string.IsNullOrWhiteSpace(columnTimeFormat) &&
            (TimeOnly.TryParseExact(text, columnTimeFormat, culture, DateTimeStyles.AllowWhiteSpaces, out result) ||
             TimeOnly.TryParseExact(text, columnTimeFormat, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out result)))
        {
            return true;
        }

        if (text.Length == 4 && int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out int hhmm))
        {
            int hh = hhmm / 100;
            int mm = hhmm % 100;
            if (hh is >= 0 and <= 23 && mm is >= 0 and <= 59)
            {
                result = new TimeOnly(hh, mm);
                return true;
            }

            result = default;
            return false;
        }

        return TimeOnly.TryParse(text, culture, DateTimeStyles.AllowWhiteSpaces, out result) ||
               TimeOnly.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out result);
    }

    private static bool TryParseTimeSpanCell(
        ParsedCell cell,
        string? columnTimeFormat,
        CultureInfo culture,
        out TimeSpan result)
    {
        if (cell.Kind == OpenXmlCellKind.DateTime && cell.DateTimeValue.HasValue)
        {
            result = cell.DateTimeValue.Value.TimeOfDay;
            return true;
        }

        if (cell.Kind == OpenXmlCellKind.Number && cell.NumericValue.HasValue)
        {
            double frac = cell.NumericValue.Value;
            if (frac is >= 0.0 and < 10.0)
            {
                result = TimeSpan.FromDays(frac);
                return true;
            }

            result = default;
            return false;
        }

        string text = cell.RawText.Trim();
        if (!string.IsNullOrWhiteSpace(columnTimeFormat) &&
            TimeSpan.TryParseExact(text, columnTimeFormat, culture, out result))
        {
            return true;
        }

        if (text.Length == 4 && int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out int hhmm))
        {
            int hh = hhmm / 100;
            int mm = hhmm % 100;
            if (hh is >= 0 and <= 23 && mm is >= 0 and <= 59)
            {
                result = new TimeSpan(hh, mm, 0);
                return true;
            }
        }

        return TimeSpan.TryParse(text, culture, out result) ||
               TimeSpan.TryParse(text, CultureInfo.InvariantCulture, out result);
    }

    private static bool TryParseBooleanCell(ParsedCell cell, out bool result)
    {
        if (cell.Kind == OpenXmlCellKind.Boolean && cell.BooleanValue.HasValue)
        {
            result = cell.BooleanValue.Value;
            return true;
        }

        if (cell.Kind == OpenXmlCellKind.Number && cell.NumericValue.HasValue)
        {
            if (cell.NumericValue.Value == 1.0)
            {
                result = true;
                return true;
            }

            if (cell.NumericValue.Value == 0.0)
            {
                result = false;
                return true;
            }
        }

        ReadOnlySpan<char> span = cell.RawText.AsSpan().Trim();
        if (span.Equals("true", StringComparison.OrdinalIgnoreCase) ||
            span.Equals("1", StringComparison.Ordinal) ||
            span.Equals("yes", StringComparison.OrdinalIgnoreCase) ||
            span.Equals("y", StringComparison.OrdinalIgnoreCase))
        {
            result = true;
            return true;
        }

        if (span.Equals("false", StringComparison.OrdinalIgnoreCase) ||
            span.Equals("0", StringComparison.Ordinal) ||
            span.Equals("no", StringComparison.OrdinalIgnoreCase) ||
            span.Equals("n", StringComparison.OrdinalIgnoreCase))
        {
            result = false;
            return true;
        }

        result = false;
        return false;
    }

    private static bool TryParseNumericCell(
        ParsedCell cell,
        Type targetType,
        CultureInfo culture,
        out object? converted)
    {
        converted = null;

        // First obtain an exact decimal or double value
        decimal? decCandidate = null;
        double? dblCandidate = null;

        if (cell.Kind == OpenXmlCellKind.Number && cell.NumericValue.HasValue)
        {
            double rawNum = cell.NumericValue.Value;
            if (double.IsNaN(rawNum) || double.IsInfinity(rawNum))
            {
                return false;
            }

            dblCandidate = rawNum;
            if (rawNum is >= (double)decimal.MinValue and <= (double)decimal.MaxValue)
            {
                decCandidate = (decimal)rawNum;
            }
        }
        else
        {
            string trimmed = cell.RawText.Trim();
            if (string.IsNullOrEmpty(trimmed))
            {
                return false;
            }

            if (decimal.TryParse(trimmed, NumberStyles.Number, culture, out decimal parsedDec) ||
                decimal.TryParse(trimmed, NumberStyles.Number, CultureInfo.InvariantCulture, out parsedDec))
            {
                decCandidate = parsedDec;
                dblCandidate = (double)parsedDec;
            }
            else if (double.TryParse(trimmed, NumberStyles.Float | NumberStyles.AllowThousands, culture, out double parsedDbl) ||
                     double.TryParse(trimmed, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out parsedDbl))
            {
                if (double.IsNaN(parsedDbl) || double.IsInfinity(parsedDbl))
                {
                    return false;
                }

                dblCandidate = parsedDbl;
            }
        }

        if (targetType == typeof(decimal))
        {
            if (decCandidate.HasValue)
            {
                converted = decCandidate.Value;
                return true;
            }

            return false;
        }

        if (targetType == typeof(double))
        {
            if (dblCandidate.HasValue)
            {
                converted = dblCandidate.Value;
                return true;
            }

            return false;
        }

        if (targetType == typeof(float))
        {
            if (dblCandidate.HasValue && dblCandidate.Value is >= float.MinValue and <= float.MaxValue)
            {
                converted = (float)dblCandidate.Value;
                return true;
            }

            return false;
        }

        // Integer target types: require exact whole number (no silent truncation of 1.5 -> 1)
        if (!decCandidate.HasValue || decCandidate.Value != Math.Truncate(decCandidate.Value))
        {
            return false;
        }

        decimal whole = decCandidate.Value;

        try
        {
            if (targetType == typeof(int) && whole is >= int.MinValue and <= int.MaxValue)
            {
                converted = (int)whole;
                return true;
            }

            if (targetType == typeof(long) && whole is >= long.MinValue and <= long.MaxValue)
            {
                converted = (long)whole;
                return true;
            }

            if (targetType == typeof(short) && whole is >= short.MinValue and <= short.MaxValue)
            {
                converted = (short)whole;
                return true;
            }

            if (targetType == typeof(byte) && whole is >= byte.MinValue and <= byte.MaxValue)
            {
                converted = (byte)whole;
                return true;
            }

            if (targetType == typeof(uint) && whole is >= uint.MinValue and <= uint.MaxValue)
            {
                converted = (uint)whole;
                return true;
            }

            if (targetType == typeof(ulong) && whole is >= ulong.MinValue and <= ulong.MaxValue)
            {
                converted = (ulong)whole;
                return true;
            }

            if (targetType == typeof(ushort) && whole is >= ushort.MinValue and <= ushort.MaxValue)
            {
                converted = (ushort)whole;
                return true;
            }

            if (targetType == typeof(sbyte) && whole is >= sbyte.MinValue and <= sbyte.MaxValue)
            {
                converted = (sbyte)whole;
                return true;
            }
        }
        catch (OverflowException)
        {
            return false;
        }

        return false;
    }

    private static bool IsRowCompletelyBlank(Dictionary<int, ParsedCell> rowCells)
    {
        foreach (ParsedCell cell in rowCells.Values)
        {
            if (!IsCellEmpty(cell))
            {
                return false;
            }
        }

        return true;
    }

    private static bool IsCellEmpty(ParsedCell? cell) =>
        cell is null ||
        cell.Kind == OpenXmlCellKind.Empty ||
        (cell.Kind == OpenXmlCellKind.Text && string.IsNullOrWhiteSpace(cell.RawText));

    private static string GetDiagnosticRawValue(ParsedCell cell) =>
        cell.Kind == OpenXmlCellKind.DateTime && cell.DateTimeValue.HasValue
            ? cell.DateTimeValue.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
            : cell.RawText;

    private static string NormalizeHeaderText(string? rawHeader) =>
        string.IsNullOrWhiteSpace(rawHeader)
            ? string.Empty
            : rawHeader.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').Trim();

    private static IReadOnlyList<ImportPropertyDescriptor> BuildPropertyDescriptors(Type targetType)
    {
        PropertyInfo[] props = targetType.GetProperties(BindingFlags.Instance | BindingFlags.Public);
        List<ImportPropertyDescriptor> list = new(props.Length);

        foreach (PropertyInfo prop in props)
        {
            if (!prop.CanWrite || prop.GetIndexParameters().Length > 0)
            {
                continue;
            }

            ExcelColumnAttribute? colAttr = prop.GetCustomAttribute<ExcelColumnAttribute>(inherit: true);
            if (colAttr?.Ignore == true)
            {
                continue;
            }

            bool hasDataAnnotationsRequired = prop.GetCustomAttribute<RequiredAttribute>(inherit: true) is not null;
            bool isRequired = (colAttr?.Required == true) || hasDataAnnotationsRequired;

            string headerName = !string.IsNullOrWhiteSpace(colAttr?.Name)
                ? colAttr.Name.Trim()
                : prop.Name;

            Type propType = prop.PropertyType;
            Type? nullableUnderlying = Nullable.GetUnderlyingType(propType);
            Type underlyingType = nullableUnderlying ?? propType;
            bool isNullableValue = nullableUnderlying is not null;
            bool isNonNullableValue = propType.IsValueType && nullableUnderlying is null;

            list.Add(new ImportPropertyDescriptor(
                prop,
                headerName,
                colAttr?.ColumnIndex ?? 0,
                isRequired,
                colAttr?.DateFormat,
                underlyingType,
                isNullableValue,
                isNonNullableValue));
        }

        return list;
    }

    private sealed record ImportPropertyDescriptor(
        PropertyInfo Property,
        string ExpectedHeaderName,
        int ExplicitColumnIndex,
        bool IsRequired,
        string? ExplicitDateFormat,
        Type UnderlyingType,
        bool IsNullableValueType,
        bool IsNonNullableValueType);

    private sealed record BoundColumn(
        int ColumnIndex,
        string DisplayColumnName,
        ImportPropertyDescriptor Descriptor);
}
