using System.Collections;
using System.Collections.Concurrent;
using System.Globalization;
using System.IO.Compression;
using System.Reflection;
using System.Text;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf;

/// <summary>
/// Generates clean, print-ready OpenXML (<c>.xlsx</c>) workbooks directly from .NET collections
/// without requiring a pre-built template file.
/// </summary>
public static class ExcelExporter
{
    private static readonly ConcurrentDictionary<Type, IReadOnlyList<ExportColumnSpec>> TypeColumnCache = new();
    private static readonly char[] InvalidSheetNameChars = ['\\', '/', '?', '*', '[', ']', ':'];

    /// <summary>
    /// Writes <paramref name="rows"/> directly to an <c>.xlsx</c> file at <paramref name="outputPath"/>.
    /// </summary>
    /// <typeparam name="T">Row type (POCO, record, anonymous object, or dictionary).</typeparam>
    /// <param name="rows">Sequence of rows to export.</param>
    /// <param name="outputPath">Destination <c>.xlsx</c> file path.</param>
    /// <param name="options">Optional export formatting and layout settings.</param>
    public static void Write<T>(IEnumerable<T> rows, string outputPath, ExcelExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(rows);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);

        ExcelExportOptions effective = options ?? new ExcelExportOptions();
        ExcelSheetData sheet = ExcelSheetData.From(effective.SheetName, rows, effective);
        WriteSheets([sheet], outputPath, effective);
    }

    /// <summary>
    /// Writes <paramref name="rows"/> directly as an <c>.xlsx</c> workbook into <paramref name="outputStream"/> without closing it.
    /// </summary>
    /// <typeparam name="T">Row type (POCO, record, anonymous object, or dictionary).</typeparam>
    /// <param name="rows">Sequence of rows to export.</param>
    /// <param name="outputStream">Writable destination stream.</param>
    /// <param name="options">Optional export formatting and layout settings.</param>
    public static void Write<T>(IEnumerable<T> rows, Stream outputStream, ExcelExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(rows);
        ArgumentNullException.ThrowIfNull(outputStream);

        ExcelExportOptions effective = options ?? new ExcelExportOptions();
        ExcelSheetData sheet = ExcelSheetData.From(effective.SheetName, rows, effective);
        WriteSheets([sheet], outputStream, effective);
    }

    /// <summary>
    /// Exports <paramref name="rows"/> into an in-memory <c>.xlsx</c> byte array.
    /// </summary>
    /// <typeparam name="T">Row type (POCO, record, anonymous object, or dictionary).</typeparam>
    /// <param name="rows">Sequence of rows to export.</param>
    /// <param name="options">Optional export formatting and layout settings.</param>
    /// <returns>Complete <c>.xlsx</c> archive bytes.</returns>
    public static byte[] WriteToBytes<T>(IEnumerable<T> rows, ExcelExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(rows);

        ExcelExportOptions effective = options ?? new ExcelExportOptions();
        ExcelSheetData sheet = ExcelSheetData.From(effective.SheetName, rows, effective);
        return WriteSheetsToBytes([sheet], effective);
    }

    /// <summary>
    /// Writes multiple worksheets into a single <c>.xlsx</c> file at <paramref name="outputPath"/>.
    /// </summary>
    /// <param name="sheets">Ordered sequence of worksheets to generate.</param>
    /// <param name="outputPath">Destination <c>.xlsx</c> file path.</param>
    /// <param name="defaultOptions">Optional default export settings for sheets without explicit per-sheet options.</param>
    public static void WriteSheets(
        IEnumerable<ExcelSheetData> sheets,
        string outputPath,
        ExcelExportOptions? defaultOptions = null)
    {
        ArgumentNullException.ThrowIfNull(sheets);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);

        string? parentDir = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrEmpty(parentDir))
        {
            Directory.CreateDirectory(parentDir);
        }

        using FileStream fs = File.Create(outputPath);
        WriteSheets(sheets, fs, defaultOptions);
    }

    /// <summary>
    /// Writes multiple worksheets into a single <c>.xlsx</c> workbook on <paramref name="outputStream"/> without closing it.
    /// </summary>
    /// <param name="sheets">Ordered sequence of worksheets to generate.</param>
    /// <param name="outputStream">Writable destination stream.</param>
    /// <param name="defaultOptions">Optional default export settings for sheets without explicit per-sheet options.</param>
    public static void WriteSheets(
        IEnumerable<ExcelSheetData> sheets,
        Stream outputStream,
        ExcelExportOptions? defaultOptions = null)
    {
        ArgumentNullException.ThrowIfNull(sheets);
        ArgumentNullException.ThrowIfNull(outputStream);

        byte[] bytes = WriteSheetsToBytes(sheets, defaultOptions);
        outputStream.Write(bytes, 0, bytes.Length);
    }

    /// <summary>
    /// Generates a multi-sheet <c>.xlsx</c> workbook as an in-memory byte array.
    /// </summary>
    /// <param name="sheets">Ordered sequence of worksheets to generate.</param>
    /// <param name="defaultOptions">Optional default export settings for sheets without explicit per-sheet options.</param>
    /// <returns>Complete <c>.xlsx</c> archive bytes.</returns>
    public static byte[] WriteSheetsToBytes(
        IEnumerable<ExcelSheetData> sheets,
        ExcelExportOptions? defaultOptions = null)
    {
        ArgumentNullException.ThrowIfNull(sheets);

        List<ExcelSheetData> sheetList = sheets.ToList();
        if (sheetList.Count == 0)
        {
            throw new ArgumentException("At least one worksheet must be provided.", nameof(sheets));
        }

        ExcelExportOptions baseOptions = defaultOptions ?? new ExcelExportOptions();
        ValidateOptions(baseOptions);

        StyleRegistry styleRegistry = new(baseOptions);
        SharedStringTable sharedStrings = new();
        HashSet<string> usedSheetNames = new(StringComparer.OrdinalIgnoreCase);
        List<(string Name, int SheetIndex, XDocument SheetDoc)> builtSheets = new(sheetList.Count);

        for (int i = 0; i < sheetList.Count; i++)
        {
            ExcelSheetData sheetData = sheetList[i];
            ExcelExportOptions sheetOpts = sheetData.Options ?? baseOptions;
            ValidateOptions(sheetOpts);

            string uniqueName = MakeUniqueSheetName(sheetData.SheetName, i + 1, usedSheetNames);
            XDocument sheetDoc = BuildWorksheetXml(
                sheetData,
                sheetOpts,
                styleRegistry,
                sharedStrings,
                isFirstSheet: i == 0);

            builtSheets.Add((uniqueName, i + 1, sheetDoc));
        }

        return PackWorkbook(builtSheets, styleRegistry.BuildStyleSheetXml(), sharedStrings);
    }

    private static void ValidateOptions(ExcelExportOptions options)
    {
        if (options.MinColumnWidth <= 0 || double.IsNaN(options.MinColumnWidth) || double.IsInfinity(options.MinColumnWidth))
        {
            throw new ArgumentOutOfRangeException(nameof(options), options.MinColumnWidth, "MinColumnWidth must be > 0.");
        }

        if (options.MaxColumnWidth < options.MinColumnWidth || double.IsNaN(options.MaxColumnWidth) || double.IsInfinity(options.MaxColumnWidth))
        {
            throw new ArgumentOutOfRangeException(nameof(options), options.MaxColumnWidth, "MaxColumnWidth must be >= MinColumnWidth.");
        }

        if (options.FontSize <= 0 || double.IsNaN(options.FontSize) || double.IsInfinity(options.FontSize))
        {
            throw new ArgumentOutOfRangeException(nameof(options), options.FontSize, "FontSize must be > 0.");
        }
    }

    private static XDocument BuildWorksheetXml(
        ExcelSheetData sheetData,
        ExcelExportOptions options,
        StyleRegistry styles,
        SharedStringTable sharedStrings,
        bool isFirstSheet)
    {
        List<object?> materializedRows = [];
        foreach (object? item in sheetData.Rows)
        {
            materializedRows.Add(item);
        }

        List<ExportColumnSpec> columns = ResolveColumns(sheetData.ElementType, materializedRows);
        int colCount = columns.Count;
        int headerRows = options.IncludeHeader && colCount > 0 ? 1 : 0;
        int totalRows = headerRows + materializedRows.Count;

        double[] maxWidths = new double[colCount];
        for (int c = 0; c < colCount; c++)
        {
            maxWidths[c] = options.MinColumnWidth;
        }

        XNamespace ns = OpenXmlNamespaces.Main;
        XElement sheetDataEl = new(ns + "sheetData");
        CultureInfo culture = options.Culture ?? CultureInfo.InvariantCulture;

        int currentRowNum = 0;

        // 1. Optional Header Row
        if (headerRows == 1)
        {
            currentRowNum = 1;
            int headerStyleIdx = styles.GetHeaderStyle(options);
            XElement headerRowEl = new(
                ns + "row",
                new XAttribute("r", "1"),
                new XAttribute("ht", "22"),
                new XAttribute("customHeight", "1"));

            for (int c = 0; c < colCount; c++)
            {
                string headerText = SanitizeXmlText(columns[c].HeaderName);
                int sstIdx = sharedStrings.GetOrAddPlainString(headerText);
                string cellRef = new CellAddress(1, c + 1).ToRelativeString();

                XElement cellEl = new(
                    ns + "c",
                    new XAttribute("r", cellRef),
                    new XAttribute("s", headerStyleIdx.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("t", "s"),
                    new XElement(ns + "v", sstIdx.ToString(CultureInfo.InvariantCulture)));

                headerRowEl.Add(cellEl);
                double headerPadding = options.EnableAutoFilter ? 5.5 : 4.0;
                maxWidths[c] = Math.Max(maxWidths[c], EstimateDisplayWidth(headerText) + headerPadding);
            }

            sheetDataEl.Add(headerRowEl);
        }

        // 2. Data Rows
        int textStyleIdx = styles.GetTextStyle(options, wrapText: false);
        int wrappedTextStyleIdx = styles.GetTextStyle(options, wrapText: true);
        int intStyleIdx = styles.GetIntegerStyle(options);
        int decStyleIdx = styles.GetDecimalStyle(options);
        int dateStyleIdx = styles.GetDateStyle(options, customDateFormat: null);
        int dateTimeStyleIdx = styles.GetDateTimeStyle(options);
        int boolStyleIdx = styles.GetBooleanStyle(options);

        int[] columnDateStyleIndices = new int[colCount];
        bool[] columnHasExplicitDateFormat = new bool[colCount];
        for (int c = 0; c < colCount; c++)
        {
            if (!string.IsNullOrWhiteSpace(columns[c].CustomDateFormat))
            {
                columnDateStyleIndices[c] = styles.GetDateStyle(options, columns[c].CustomDateFormat);
                columnHasExplicitDateFormat[c] = true;
            }
            else
            {
                columnDateStyleIndices[c] = dateStyleIdx;
            }
        }

        for (int r = 0; r < materializedRows.Count; r++)
        {
            currentRowNum++;
            object? rowObj = materializedRows[r];
            XElement rowEl = new(
                ns + "row",
                new XAttribute("r", currentRowNum.ToString(CultureInfo.InvariantCulture)));

            int maxLinesInRow = 1;
            for (int c = 0; c < colCount; c++)
            {
                object? rawVal = rowObj is not null ? columns[c].ValueGetter(rowObj) : null;
                string cellRef = new CellAddress(currentRowNum, c + 1).ToRelativeString();

                XElement cellEl = BuildCellElement(
                    ns,
                    cellRef,
                    rawVal,
                    sharedStrings,
                    textStyleIdx,
                    wrappedTextStyleIdx,
                    intStyleIdx,
                    decStyleIdx,
                    columnDateStyleIndices[c],
                    columnHasExplicitDateFormat[c],
                    dateTimeStyleIdx,
                    boolStyleIdx,
                    culture,
                    out double estimatedWidth,
                    out int lineCount);

                rowEl.Add(cellEl);
                if (estimatedWidth > maxWidths[c])
                {
                    maxWidths[c] = estimatedWidth;
                }

                if (lineCount > maxLinesInRow)
                {
                    maxLinesInRow = lineCount;
                }
            }

            double rowHeight = Math.Min(240.0, maxLinesInRow == 1 ? 18.0 : (maxLinesInRow * 16.0) + 4.0);
            rowEl.SetAttributeValue("ht", rowHeight.ToString(CultureInfo.InvariantCulture));
            rowEl.SetAttributeValue("customHeight", "1");

            sheetDataEl.Add(rowEl);
        }

        // 3. Assemble worksheet in strict ISO/IEC 29500-1 CT_Worksheet sequence
        XElement worksheetRoot = new(ns + "worksheet");

        // <dimension>
        string dimRef = colCount > 0 && totalRows > 0
            ? new CellRange(new CellAddress(1, 1), new CellAddress(totalRows, colCount)).ToString()
            : "A1";
        worksheetRoot.Add(new XElement(ns + "dimension", new XAttribute("ref", dimRef)));

        // <sheetViews> (with optional frozen header row)
        XElement sheetViewEl = new(ns + "sheetView", new XAttribute("workbookViewId", "0"));
        if (isFirstSheet)
        {
            sheetViewEl.Add(new XAttribute("tabSelected", "1"));
        }

        if (options.FreezeHeaderRow && headerRows == 1)
        {
            sheetViewEl.Add(
                new XElement(
                    ns + "pane",
                    new XAttribute("ySplit", "1"),
                    new XAttribute("topLeftCell", "A2"),
                    new XAttribute("activePane", "bottomLeft"),
                    new XAttribute("state", "frozen")),
                new XElement(
                    ns + "selection",
                    new XAttribute("pane", "bottomLeft"),
                    new XAttribute("activeCell", "A2"),
                    new XAttribute("sqref", "A2")));
        }

        worksheetRoot.Add(new XElement(ns + "sheetViews", sheetViewEl));
        worksheetRoot.Add(new XElement(ns + "sheetFormatPr", new XAttribute("defaultRowHeight", "18")));

        // <cols>
        if (options.AutoFitColumns && colCount > 0)
        {
            XElement colsEl = new(ns + "cols");
            for (int c = 0; c < colCount; c++)
            {
                double clamped = Math.Clamp(maxWidths[c], options.MinColumnWidth, options.MaxColumnWidth);
                string colNum = (c + 1).ToString(CultureInfo.InvariantCulture);
                colsEl.Add(new XElement(
                    ns + "col",
                    new XAttribute("min", colNum),
                    new XAttribute("max", colNum),
                    new XAttribute("width", Math.Round(clamped, 2).ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("customWidth", "1")));
            }

            worksheetRoot.Add(colsEl);
        }

        // <sheetData>
        worksheetRoot.Add(sheetDataEl);

        // <autoFilter>
        if (options.EnableAutoFilter && headerRows == 1 && colCount > 0)
        {
            int filterEndRow = Math.Max(1, totalRows);
            string filterRef = new CellRange(new CellAddress(1, 1), new CellAddress(filterEndRow, colCount)).ToString();
            worksheetRoot.Add(new XElement(ns + "autoFilter", new XAttribute("ref", filterRef)));
        }

        // <pageMargins> & <pageSetup> (A4, auto-landscape for wide tables)
        worksheetRoot.Add(new XElement(
            ns + "pageMargins",
            new XAttribute("left", "0.5"),
            new XAttribute("right", "0.5"),
            new XAttribute("top", "0.6"),
            new XAttribute("bottom", "0.6"),
            new XAttribute("header", "0.3"),
            new XAttribute("footer", "0.3")));

        string orientation = colCount >= 7 ? "landscape" : "portrait";
        worksheetRoot.Add(new XElement(
            ns + "pageSetup",
            new XAttribute("paperSize", "9"),
            new XAttribute("orientation", orientation)));

        return new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), worksheetRoot);
    }

    private static XElement BuildCellElement(
        XNamespace ns,
        string cellRef,
        object? value,
        SharedStringTable sharedStrings,
        int textStyleIdx,
        int wrappedTextStyleIdx,
        int intStyleIdx,
        int decStyleIdx,
        int dateStyleIdx,
        bool hasExplicitColumnDateFormat,
        int dateTimeStyleIdx,
        int boolStyleIdx,
        CultureInfo culture,
        out double estimatedWidth,
        out int lineCount)
    {
        lineCount = 1;

        if (value is null)
        {
            estimatedWidth = 0;
            return new XElement(
                ns + "c",
                new XAttribute("r", cellRef),
                new XAttribute("s", textStyleIdx.ToString(CultureInfo.InvariantCulture)));
        }

        switch (value)
        {
            case string strVal:
            {
                string clean = SanitizeXmlText(strVal);
                int sstIdx = sharedStrings.GetOrAddPlainString(clean);
                lineCount = CountTextLines(clean);
                int style = lineCount > 1 ? wrappedTextStyleIdx : textStyleIdx;
                estimatedWidth = EstimateDisplayWidth(clean) + 3.0;
                return new XElement(
                    ns + "c",
                    new XAttribute("r", cellRef),
                    new XAttribute("s", style.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("t", "s"),
                    new XElement(ns + "v", sstIdx.ToString(CultureInfo.InvariantCulture)));
            }

            case bool boolVal:
            {
                estimatedWidth = 8.0;
                return new XElement(
                    ns + "c",
                    new XAttribute("r", cellRef),
                    new XAttribute("s", boolStyleIdx.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("t", "b"),
                    new XElement(ns + "v", boolVal ? "1" : "0"));
            }

            case DateTime dtVal:
                return BuildDateCell(ns, cellRef, dtVal, sharedStrings, textStyleIdx, dateStyleIdx, hasExplicitColumnDateFormat, dateTimeStyleIdx, out estimatedWidth);

            case DateTimeOffset dtoVal:
                return BuildDateCell(ns, cellRef, dtoVal.DateTime, sharedStrings, textStyleIdx, dateStyleIdx, hasExplicitColumnDateFormat, dateTimeStyleIdx, out estimatedWidth);

            case DateOnly dateOnlyVal:
                return BuildDateCell(ns, cellRef, dateOnlyVal.ToDateTime(TimeOnly.MinValue), sharedStrings, textStyleIdx, dateStyleIdx, hasExplicitColumnDateFormat, dateTimeStyleIdx, out estimatedWidth);

            case TimeOnly timeOnlyVal:
            {
                string cleanTime = timeOnlyVal.Second == 0
                    ? timeOnlyVal.ToString("HH:mm", CultureInfo.InvariantCulture)
                    : timeOnlyVal.ToString("HH:mm:ss", CultureInfo.InvariantCulture);
                int sstIdx = sharedStrings.GetOrAddPlainString(cleanTime);
                estimatedWidth = cleanTime.Length + 4.0;
                return new XElement(
                    ns + "c",
                    new XAttribute("r", cellRef),
                    new XAttribute("s", textStyleIdx.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("t", "s"),
                    new XElement(ns + "v", sstIdx.ToString(CultureInfo.InvariantCulture)));
            }

            case byte or sbyte or short or ushort or int or uint or long or ulong:
            {
                string numText = Convert.ToString(value, CultureInfo.InvariantCulture)!;
                estimatedWidth = numText.Length + (numText.Length / 3) + 4.0;
                return new XElement(
                    ns + "c",
                    new XAttribute("r", cellRef),
                    new XAttribute("s", intStyleIdx.ToString(CultureInfo.InvariantCulture)),
                    new XElement(ns + "v", numText));
            }

            case decimal decVal:
            {
                string numText = decVal.ToString(CultureInfo.InvariantCulture);
                bool isWhole = decVal == Math.Truncate(decVal);
                int style = isWhole ? intStyleIdx : decStyleIdx;
                estimatedWidth = numText.Length + (numText.Length / 3) + 4.0;
                return new XElement(
                    ns + "c",
                    new XAttribute("r", cellRef),
                    new XAttribute("s", style.ToString(CultureInfo.InvariantCulture)),
                    new XElement(ns + "v", numText));
            }

            case double dblVal when !double.IsNaN(dblVal) && !double.IsInfinity(dblVal):
            {
                string numText = dblVal.ToString("G17", CultureInfo.InvariantCulture);
                int style = Math.Truncate(dblVal) == dblVal ? intStyleIdx : decStyleIdx;
                estimatedWidth = Math.Min(22.0, numText.Length + 4.0);
                return new XElement(
                    ns + "c",
                    new XAttribute("r", cellRef),
                    new XAttribute("s", style.ToString(CultureInfo.InvariantCulture)),
                    new XElement(ns + "v", numText));
            }

            case float fltVal when !float.IsNaN(fltVal) && !float.IsInfinity(fltVal):
            {
                string numText = fltVal.ToString("G9", CultureInfo.InvariantCulture);
                int style = MathF.Truncate(fltVal) == fltVal ? intStyleIdx : decStyleIdx;
                estimatedWidth = Math.Min(18.0, numText.Length + 4.0);
                return new XElement(
                    ns + "c",
                    new XAttribute("r", cellRef),
                    new XAttribute("s", style.ToString(CultureInfo.InvariantCulture)),
                    new XElement(ns + "v", numText));
            }

            default:
            {
                string raw = value is IFormattable formattable
                    ? formattable.ToString(null, culture)
                    : Convert.ToString(value, culture) ?? string.Empty;
                string clean = SanitizeXmlText(raw);
                int sstIdx = sharedStrings.GetOrAddPlainString(clean);
                estimatedWidth = EstimateDisplayWidth(clean) + 3.0;
                return new XElement(
                    ns + "c",
                    new XAttribute("r", cellRef),
                    new XAttribute("s", textStyleIdx.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("t", "s"),
                    new XElement(ns + "v", sstIdx.ToString(CultureInfo.InvariantCulture)));
            }
        }
    }

    private static XElement BuildDateCell(
        XNamespace ns,
        string cellRef,
        DateTime dtVal,
        SharedStringTable sharedStrings,
        int textStyleIdx,
        int dateStyleIdx,
        bool hasExplicitColumnDateFormat,
        int dateTimeStyleIdx,
        out double estimatedWidth)
    {
        if (dtVal.Year < 1900)
        {
            string fallback = dtVal.TimeOfDay == TimeSpan.Zero
                ? dtVal.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                : dtVal.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture);
            int sstIdx = sharedStrings.GetOrAddPlainString(fallback);
            estimatedWidth = fallback.Length + 3.0;
            return new XElement(
                ns + "c",
                new XAttribute("r", cellRef),
                new XAttribute("s", textStyleIdx.ToString(CultureInfo.InvariantCulture)),
                new XAttribute("t", "s"),
                new XElement(ns + "v", sstIdx.ToString(CultureInfo.InvariantCulture)));
        }

        bool hasTime = dtVal.TimeOfDay != TimeSpan.Zero;
        int style = (hasTime && !hasExplicitColumnDateFormat) ? dateTimeStyleIdx : dateStyleIdx;
        estimatedWidth = hasTime ? 19.0 : 14.0;
        double serial = dtVal.ToOADate();

        return new XElement(
            ns + "c",
            new XAttribute("r", cellRef),
            new XAttribute("s", style.ToString(CultureInfo.InvariantCulture)),
            new XElement(ns + "v", serial.ToString("G17", CultureInfo.InvariantCulture)));
    }

    private static int CountTextLines(string text)
    {
        int lines = 1;
        foreach (char ch in text)
        {
            if (ch == '\n')
            {
                lines++;
            }
        }

        return lines;
    }

    private static List<ExportColumnSpec> ResolveColumns(Type? declaredElementType, List<object?> rows)
    {
        object? firstNonNull = rows.FirstOrDefault(r => r is not null);
        Type? effectiveType = firstNonNull?.GetType() ?? declaredElementType;

        if (effectiveType is null || effectiveType == typeof(object))
        {
            return [];
        }

        // Dictionary / ExpandoObject rows: gather distinct keys in first-seen order
        if (typeof(IDictionary).IsAssignableFrom(effectiveType) || IsStringReadOnlyDictionary(effectiveType))
        {
            List<string> orderedKeys = [];
            HashSet<string> seen = new(StringComparer.OrdinalIgnoreCase);

            foreach (object? row in rows)
            {
                if (row is null)
                {
                    continue;
                }

                foreach (string key in EnumerateDictionaryKeys(row))
                {
                    if (seen.Add(key))
                    {
                        orderedKeys.Add(key);
                    }
                }
            }

            List<ExportColumnSpec> dictCols = new(orderedKeys.Count);
            foreach (string key in orderedKeys)
            {
                string capturedKey = key;
                dictCols.Add(new ExportColumnSpec(
                    capturedKey,
                    CustomDateFormat: null,
                    row => ReadDictionaryValue(row, capturedKey)));
            }

            return dictCols;
        }

        // Strongly-typed POCO / record / anonymous object
        return TypeColumnCache.GetOrAdd(effectiveType, BuildPocoColumns).ToList();
    }

    private static IReadOnlyList<ExportColumnSpec> BuildPocoColumns(Type type)
    {
        PropertyInfo[] props = type.GetProperties(BindingFlags.Instance | BindingFlags.Public);
        List<(int OrderKey, int OriginalIndex, ExportColumnSpec Spec)> ordered = new(props.Length);

        for (int i = 0; i < props.Length; i++)
        {
            PropertyInfo prop = props[i];
            if (!prop.CanRead || prop.GetIndexParameters().Length > 0)
            {
                continue;
            }

            ExcelColumnAttribute? attr = prop.GetCustomAttribute<ExcelColumnAttribute>(inherit: true);
            if (attr?.Ignore == true)
            {
                continue;
            }

            string header = !string.IsNullOrWhiteSpace(attr?.Name) ? attr.Name.Trim() : prop.Name;
            int sortKey = attr is { ColumnIndex: > 0 } ? attr.ColumnIndex : int.MaxValue;
            PropertyInfo capturedProp = prop;

            ordered.Add((
                sortKey,
                i,
                new ExportColumnSpec(
                    header,
                    attr?.DateFormat,
                    obj => capturedProp.GetValue(obj))));
        }

        return ordered
            .OrderBy(x => x.OrderKey)
            .ThenBy(x => x.OriginalIndex)
            .Select(x => x.Spec)
            .ToList();
    }

    private static bool IsStringReadOnlyDictionary(Type type) =>
        type.GetInterfaces().Any(i =>
            i.IsGenericType &&
            i.GetGenericTypeDefinition() == typeof(IReadOnlyDictionary<,>) &&
            i.GetGenericArguments()[0] == typeof(string));

    private static IEnumerable<string> EnumerateDictionaryKeys(object dictObj)
    {
        if (dictObj is IDictionary<string, object?> typed)
        {
            return typed.Keys;
        }

        if (dictObj is IDictionary nonGeneric)
        {
            List<string> keys = [];
            foreach (object? k in nonGeneric.Keys)
            {
                if (k is not null)
                {
                    keys.Add(Convert.ToString(k, CultureInfo.InvariantCulture) ?? string.Empty);
                }
            }

            return keys;
        }

        if (dictObj is IEnumerable enumerable)
        {
            List<string> keys = [];
            foreach (object? entry in enumerable)
            {
                if (entry is null)
                {
                    continue;
                }

                if (entry.GetType().GetProperty("Key")?.GetValue(entry) is string keyStr)
                {
                    keys.Add(keyStr);
                }
            }

            return keys;
        }

        return [];
    }

    private static object? ReadDictionaryValue(object dictObj, string key)
    {
        if (dictObj is IDictionary<string, object?> typed)
        {
            if (typed.TryGetValue(key, out object? val))
            {
                return val;
            }

            foreach (KeyValuePair<string, object?> kvp in typed)
            {
                if (string.Equals(kvp.Key, key, StringComparison.OrdinalIgnoreCase))
                {
                    return kvp.Value;
                }
            }

            return null;
        }

        if (dictObj is IDictionary nonGeneric)
        {
            if (nonGeneric.Contains(key))
            {
                return nonGeneric[key];
            }

            foreach (DictionaryEntry entry in nonGeneric)
            {
                if (entry.Key is string ks && string.Equals(ks, key, StringComparison.OrdinalIgnoreCase))
                {
                    return entry.Value;
                }
            }

            return null;
        }

        if (dictObj is IEnumerable enumerable)
        {
            foreach (object? entry in enumerable)
            {
                if (entry is null)
                {
                    continue;
                }

                Type entryType = entry.GetType();
                if (entryType.GetProperty("Key")?.GetValue(entry) is string ks &&
                    string.Equals(ks, key, StringComparison.OrdinalIgnoreCase))
                {
                    return entryType.GetProperty("Value")?.GetValue(entry);
                }
            }
        }

        return null;
    }

    private static double EstimateDisplayWidth(string text)
    {
        if (string.IsNullOrEmpty(text))
        {
            return 0;
        }

        double maxLine = 0;
        double currentLine = 0;

        foreach (char ch in text)
        {
            if (ch == '\r')
            {
                continue;
            }

            if (ch == '\n')
            {
                maxLine = Math.Max(maxLine, currentLine);
                currentLine = 0;
                continue;
            }

            // Full-width CJK / East Asian characters occupy ~2 Latin column units in Excel
            currentLine += IsWideEastAsianChar(ch) ? 2.0 : 1.05;
        }

        return Math.Max(maxLine, currentLine);
    }

    private static bool IsWideEastAsianChar(char ch) =>
        ch is (>= '\u2E80' and <= '\u9FFF')
            or (>= '\uAC00' and <= '\uD7AF')
            or (>= '\uF900' and <= '\uFAFF')
            or (>= '\uFF00' and <= '\uFF60');

    private static string SanitizeXmlText(string text)
    {
        if (string.IsNullOrEmpty(text))
        {
            return string.Empty;
        }

        bool needsClean = false;
        foreach (char ch in text)
        {
            if (ch < 0x20 && ch != '\t' && ch != '\n' && ch != '\r')
            {
                needsClean = true;
                break;
            }
        }

        if (!needsClean)
        {
            return text;
        }

        StringBuilder sb = new(text.Length);
        foreach (char ch in text)
        {
            if (ch >= 0x20 || ch == '\t' || ch == '\n' || ch == '\r')
            {
                sb.Append(ch);
            }
        }

        return sb.ToString();
    }

    private static string MakeUniqueSheetName(string requested, int fallbackIndex, HashSet<string> usedNames)
    {
        StringBuilder sb = new(31);
        foreach (char ch in requested.Trim())
        {
            if (Array.IndexOf(InvalidSheetNameChars, ch) < 0 && ch >= 0x20)
            {
                sb.Append(ch);
            }
        }

        // Excel forbids leading or trailing apostrophe in sheet names
        string clean = sb.ToString().Trim('\'').Trim();
        if (string.IsNullOrEmpty(clean))
        {
            clean = $"Sheet{fallbackIndex.ToString(CultureInfo.InvariantCulture)}";
        }

        if (clean.Length > 31)
        {
            clean = clean[..31];
        }

        if (usedNames.Add(clean))
        {
            return clean;
        }

        for (int suffix = 2; suffix < 10_000; suffix++)
        {
            string tag = $" ({suffix.ToString(CultureInfo.InvariantCulture)})";
            int maxBaseLen = Math.Max(1, 31 - tag.Length);
            string candidate = string.Concat(clean.Length > maxBaseLen ? clean[..maxBaseLen] : clean, tag);
            if (usedNames.Add(candidate))
            {
                return candidate;
            }
        }

        throw new InvalidOperationException("Unable to generate a unique worksheet name.");
    }

    private static byte[] PackWorkbook(
        List<(string Name, int SheetIndex, XDocument SheetDoc)> sheets,
        XDocument stylesDoc,
        SharedStringTable sharedStrings)
    {
        XNamespace ctNs = OpenXmlNamespaces.ContentTypes;
        XNamespace pkgRelNs = OpenXmlNamespaces.PackageRelationships;
        XNamespace mainNs = OpenXmlNamespaces.Main;
        XNamespace officeRelNs = OpenXmlNamespaces.OfficeRelationships;

        // 1. [Content_Types].xml
        XElement typesRoot = new(
            ctNs + "Types",
            new XElement(ctNs + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
            new XElement(ctNs + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")),
            new XElement(ctNs + "Override", new XAttribute("PartName", "/xl/workbook.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")),
            new XElement(ctNs + "Override", new XAttribute("PartName", "/xl/styles.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml")),
            new XElement(ctNs + "Override", new XAttribute("PartName", "/xl/sharedStrings.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml")));

        foreach ((_, int idx, _) in sheets)
        {
            typesRoot.Add(new XElement(
                ctNs + "Override",
                new XAttribute("PartName", $"/xl/worksheets/sheet{idx.ToString(CultureInfo.InvariantCulture)}.xml"),
                new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")));
        }

        XDocument contentTypesDoc = new(new XDeclaration("1.0", "UTF-8", "yes"), typesRoot);

        // 2. _rels/.rels
        XDocument rootRelsDoc = new(
            new XDeclaration("1.0", "UTF-8", "yes"),
            new XElement(
                pkgRelNs + "Relationships",
                new XElement(
                    pkgRelNs + "Relationship",
                    new XAttribute("Id", "rId1"),
                    new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"),
                    new XAttribute("Target", "xl/workbook.xml"))));

        // 3. xl/workbook.xml & xl/_rels/workbook.xml.rels
        XElement sheetsEl = new(mainNs + "sheets");
        XElement wbRelsRoot = new(pkgRelNs + "Relationships");

        for (int i = 0; i < sheets.Count; i++)
        {
            (string name, int idx, _) = sheets[i];
            string rId = $"rId{(i + 1).ToString(CultureInfo.InvariantCulture)}";
            string sheetIdxStr = idx.ToString(CultureInfo.InvariantCulture);

            sheetsEl.Add(new XElement(
                mainNs + "sheet",
                new XAttribute("name", name),
                new XAttribute("sheetId", sheetIdxStr),
                new XAttribute(officeRelNs + "id", rId)));

            wbRelsRoot.Add(new XElement(
                pkgRelNs + "Relationship",
                new XAttribute("Id", rId),
                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"),
                new XAttribute("Target", $"worksheets/sheet{sheetIdxStr}.xml")));
        }

        string stylesRelId = $"rId{(sheets.Count + 1).ToString(CultureInfo.InvariantCulture)}";
        string sstRelId = $"rId{(sheets.Count + 2).ToString(CultureInfo.InvariantCulture)}";

        wbRelsRoot.Add(
            new XElement(
                pkgRelNs + "Relationship",
                new XAttribute("Id", stylesRelId),
                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"),
                new XAttribute("Target", "styles.xml")),
            new XElement(
                pkgRelNs + "Relationship",
                new XAttribute("Id", sstRelId),
                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"),
                new XAttribute("Target", "sharedStrings.xml")));

        XDocument workbookDoc = new(
            new XDeclaration("1.0", "UTF-8", "yes"),
            new XElement(
                mainNs + "workbook",
                new XAttribute(XNamespace.Xmlns + "r", officeRelNs.NamespaceName),
                sheetsEl));

        XDocument wbRelsDoc = new(new XDeclaration("1.0", "UTF-8", "yes"), wbRelsRoot);
        XDocument sstDoc = sharedStrings.ToXDocument();

        // 4. Write all parts into a compact, deterministic .xlsx ZIP archive
        using MemoryStream ms = new();
        using (ZipArchive zip = new(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteXmlEntry(zip, "[Content_Types].xml", contentTypesDoc);
            WriteXmlEntry(zip, "_rels/.rels", rootRelsDoc);
            WriteXmlEntry(zip, "xl/workbook.xml", workbookDoc);
            WriteXmlEntry(zip, "xl/_rels/workbook.xml.rels", wbRelsDoc);
            WriteXmlEntry(zip, "xl/styles.xml", stylesDoc);
            WriteXmlEntry(zip, "xl/sharedStrings.xml", sstDoc);

            foreach ((_, int idx, XDocument sheetDoc) in sheets)
            {
                WriteXmlEntry(zip, $"xl/worksheets/sheet{idx.ToString(CultureInfo.InvariantCulture)}.xml", sheetDoc);
            }
        }

        return ms.ToArray();
    }

    private static void WriteXmlEntry(ZipArchive zip, string entryPath, XDocument doc)
    {
        ZipArchiveEntry entry = zip.CreateEntry(entryPath, CompressionLevel.Optimal);
        using Stream stream = entry.Open();
        using StreamWriter writer = new(stream, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        doc.Save(writer, SaveOptions.DisableFormatting);
    }

    private sealed record ExportColumnSpec(
        string HeaderName,
        string? CustomDateFormat,
        Func<object, object?> ValueGetter);

    private sealed class StyleRegistry
    {
        private readonly Dictionary<string, int> _numFmtIds = new(StringComparer.Ordinal);
        private readonly List<(int Id, string FormatCode)> _customNumFmts = [];
        private readonly Dictionary<string, int> _fontKeyToIndex = new(StringComparer.OrdinalIgnoreCase);
        private readonly List<(string Name, double Size, bool Bold)> _fonts = [];
        private readonly Dictionary<string, int> _xfKeyToIndex = new(StringComparer.Ordinal);
        private readonly List<XfDef> _xfs = [];
        private int _nextCustomNumFmtId = 164;

        public StyleRegistry(ExcelExportOptions baseOptions)
        {
            // Font 0: default workbook font
            _ = GetOrAddFont(baseOptions.FontName, baseOptions.FontSize, bold: false);

            // Style index 0: mandatory default Normal cellXf
            _xfs.Add(new XfDef(NumFmtId: 0, FontId: 0, FillId: 0, BorderId: 0, Horizontal: null, Vertical: null, WrapText: false));
        }

        public int GetHeaderStyle(ExcelExportOptions opts)
        {
            int boldFontId = GetOrAddFont(opts.FontName, opts.FontSize, bold: true);
            return opts.ApplyTableStyling
                ? GetOrAddXf(0, fontId: boldFontId, fillId: 2, borderId: 1, horizontal: "center", vertical: "center", wrapText: true)
                : GetOrAddXf(0, fontId: boldFontId, fillId: 0, borderId: 0, horizontal: null, vertical: null, wrapText: false);
        }

        public int GetTextStyle(ExcelExportOptions opts, bool wrapText)
        {
            int fontId = GetOrAddFont(opts.FontName, opts.FontSize, bold: false);
            return opts.ApplyTableStyling
                ? GetOrAddXf(49, fontId: fontId, fillId: 0, borderId: 1, horizontal: "left", vertical: "center", wrapText: wrapText)
                : GetOrAddXf(49, fontId: fontId, fillId: 0, borderId: 0, horizontal: null, vertical: null, wrapText: wrapText);
        }

        public int GetIntegerStyle(ExcelExportOptions opts)
        {
            int fontId = GetOrAddFont(opts.FontName, opts.FontSize, bold: false);
            int numFmt = RegisterNumFmt(string.IsNullOrWhiteSpace(opts.IntegerFormat) ? "#,##0" : opts.IntegerFormat);
            return opts.ApplyTableStyling
                ? GetOrAddXf(numFmt, fontId: fontId, fillId: 0, borderId: 1, horizontal: "right", vertical: "center", wrapText: false)
                : GetOrAddXf(numFmt, fontId: fontId, fillId: 0, borderId: 0, horizontal: null, vertical: null, wrapText: false);
        }

        public int GetDecimalStyle(ExcelExportOptions opts)
        {
            int fontId = GetOrAddFont(opts.FontName, opts.FontSize, bold: false);
            int numFmt = RegisterNumFmt(string.IsNullOrWhiteSpace(opts.DecimalFormat) ? "#,##0.00" : opts.DecimalFormat);
            return opts.ApplyTableStyling
                ? GetOrAddXf(numFmt, fontId: fontId, fillId: 0, borderId: 1, horizontal: "right", vertical: "center", wrapText: false)
                : GetOrAddXf(numFmt, fontId: fontId, fillId: 0, borderId: 0, horizontal: null, vertical: null, wrapText: false);
        }

        public int GetDateStyle(ExcelExportOptions opts, string? customDateFormat)
        {
            int fontId = GetOrAddFont(opts.FontName, opts.FontSize, bold: false);
            string code = !string.IsNullOrWhiteSpace(customDateFormat)
                ? NormalizeExcelDateFormatCode(customDateFormat)
                : NormalizeExcelDateFormatCode(string.IsNullOrWhiteSpace(opts.DateFormat) ? "yyyy/mm/dd" : opts.DateFormat);

            int numFmt = RegisterNumFmt(code);
            return opts.ApplyTableStyling
                ? GetOrAddXf(numFmt, fontId: fontId, fillId: 0, borderId: 1, horizontal: "center", vertical: "center", wrapText: false)
                : GetOrAddXf(numFmt, fontId: fontId, fillId: 0, borderId: 0, horizontal: null, vertical: null, wrapText: false);
        }

        public int GetDateTimeStyle(ExcelExportOptions opts)
        {
            int fontId = GetOrAddFont(opts.FontName, opts.FontSize, bold: false);
            string code = NormalizeExcelDateFormatCode(string.IsNullOrWhiteSpace(opts.DateTimeFormat) ? "yyyy/mm/dd hh:mm" : opts.DateTimeFormat);
            int numFmt = RegisterNumFmt(code);
            return opts.ApplyTableStyling
                ? GetOrAddXf(numFmt, fontId: fontId, fillId: 0, borderId: 1, horizontal: "center", vertical: "center", wrapText: false)
                : GetOrAddXf(numFmt, fontId: fontId, fillId: 0, borderId: 0, horizontal: null, vertical: null, wrapText: false);
        }

        public int GetBooleanStyle(ExcelExportOptions opts)
        {
            int fontId = GetOrAddFont(opts.FontName, opts.FontSize, bold: false);
            return opts.ApplyTableStyling
                ? GetOrAddXf(0, fontId: fontId, fillId: 0, borderId: 1, horizontal: "center", vertical: "center", wrapText: false)
                : GetOrAddXf(0, fontId: fontId, fillId: 0, borderId: 0, horizontal: null, vertical: null, wrapText: false);
        }

        public XDocument BuildStyleSheetXml()
        {
            XNamespace ns = OpenXmlNamespaces.Main;
            XElement root = new(ns + "styleSheet");

            if (_customNumFmts.Count > 0)
            {
                XElement numFmtsEl = new(ns + "numFmts", new XAttribute("count", _customNumFmts.Count.ToString(CultureInfo.InvariantCulture)));
                foreach ((int id, string code) in _customNumFmts)
                {
                    numFmtsEl.Add(new XElement(
                        ns + "numFmt",
                        new XAttribute("numFmtId", id.ToString(CultureInfo.InvariantCulture)),
                        new XAttribute("formatCode", code)));
                }

                root.Add(numFmtsEl);
            }

            XElement fontsEl = new(ns + "fonts", new XAttribute("count", _fonts.Count.ToString(CultureInfo.InvariantCulture)));
            foreach ((string name, double size, bool bold) in _fonts)
            {
                XElement fontEl = new(ns + "font");
                if (bold)
                {
                    fontEl.Add(new XElement(ns + "b"));
                }

                fontEl.Add(new XElement(ns + "sz", new XAttribute("val", size.ToString(CultureInfo.InvariantCulture))));
                fontEl.Add(new XElement(ns + "name", new XAttribute("val", name)));
                fontsEl.Add(fontEl);
            }

            root.Add(fontsEl);

            // Fills: 0 = none, 1 = gray125 (mandatory by OOXML/Excel), 2 = soft blue header tint (#DDEBF7)
            root.Add(new XElement(
                ns + "fills",
                new XAttribute("count", "3"),
                new XElement(ns + "fill", new XElement(ns + "patternFill", new XAttribute("patternType", "none"))),
                new XElement(ns + "fill", new XElement(ns + "patternFill", new XAttribute("patternType", "gray125"))),
                new XElement(
                    ns + "fill",
                    new XElement(
                        ns + "patternFill",
                        new XAttribute("patternType", "solid"),
                        new XElement(ns + "fgColor", new XAttribute("rgb", "FFDDEBF7")),
                        new XElement(ns + "bgColor", new XAttribute("indexed", "64"))))));

            // Borders: 0 = none, 1 = thin #BFBFBF gridlines
            root.Add(new XElement(
                ns + "borders",
                new XAttribute("count", "2"),
                new XElement(
                    ns + "border",
                    new XElement(ns + "left"),
                    new XElement(ns + "right"),
                    new XElement(ns + "top"),
                    new XElement(ns + "bottom"),
                    new XElement(ns + "diagonal")),
                new XElement(
                    ns + "border",
                    new XElement(ns + "left", new XAttribute("style", "thin"), new XElement(ns + "color", new XAttribute("rgb", "FFBFBFBF"))),
                    new XElement(ns + "right", new XAttribute("style", "thin"), new XElement(ns + "color", new XAttribute("rgb", "FFBFBFBF"))),
                    new XElement(ns + "top", new XAttribute("style", "thin"), new XElement(ns + "color", new XAttribute("rgb", "FFBFBFBF"))),
                    new XElement(ns + "bottom", new XAttribute("style", "thin"), new XElement(ns + "color", new XAttribute("rgb", "FFBFBFBF"))),
                    new XElement(ns + "diagonal"))));

            root.Add(new XElement(
                ns + "cellStyleXfs",
                new XAttribute("count", "1"),
                new XElement(
                    ns + "xf",
                    new XAttribute("numFmtId", "0"),
                    new XAttribute("fontId", "0"),
                    new XAttribute("fillId", "0"),
                    new XAttribute("borderId", "0"))));

            XElement cellXfsEl = new(ns + "cellXfs", new XAttribute("count", _xfs.Count.ToString(CultureInfo.InvariantCulture)));
            foreach (XfDef xf in _xfs)
            {
                XElement xfEl = new(
                    ns + "xf",
                    new XAttribute("numFmtId", xf.NumFmtId.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("fontId", xf.FontId.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("fillId", xf.FillId.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("borderId", xf.BorderId.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("xfId", "0"));

                if (xf.NumFmtId != 0)
                {
                    xfEl.Add(new XAttribute("applyNumberFormat", "1"));
                }

                if (xf.FontId != 0)
                {
                    xfEl.Add(new XAttribute("applyFont", "1"));
                }

                if (xf.FillId != 0)
                {
                    xfEl.Add(new XAttribute("applyFill", "1"));
                }

                if (xf.BorderId != 0)
                {
                    xfEl.Add(new XAttribute("applyBorder", "1"));
                }

                if (xf.Horizontal is not null || xf.Vertical is not null || xf.WrapText)
                {
                    xfEl.Add(new XAttribute("applyAlignment", "1"));
                    XElement alignEl = new(ns + "alignment");
                    if (xf.Horizontal is not null)
                    {
                        alignEl.Add(new XAttribute("horizontal", xf.Horizontal));
                    }

                    if (xf.Vertical is not null)
                    {
                        alignEl.Add(new XAttribute("vertical", xf.Vertical));
                    }

                    if (xf.WrapText)
                    {
                        alignEl.Add(new XAttribute("wrapText", "1"));
                    }

                    xfEl.Add(alignEl);
                }

                cellXfsEl.Add(xfEl);
            }

            root.Add(cellXfsEl);
            root.Add(new XElement(
                ns + "cellStyles",
                new XAttribute("count", "1"),
                new XElement(
                    ns + "cellStyle",
                    new XAttribute("name", "Normal"),
                    new XAttribute("xfId", "0"),
                    new XAttribute("builtinId", "0"))));

            return new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), root);
        }

        private int GetOrAddFont(string? fontName, double fontSize, bool bold)
        {
            string cleanName = string.IsNullOrWhiteSpace(fontName) ? "Calibri" : fontName.Trim();
            string key = string.Format(
                CultureInfo.InvariantCulture,
                "{0}|{1}|{2}",
                cleanName,
                fontSize,
                bold ? "1" : "0");

            if (_fontKeyToIndex.TryGetValue(key, out int existing))
            {
                return existing;
            }

            int idx = _fonts.Count;
            _fonts.Add((cleanName, fontSize, bold));
            _fontKeyToIndex[key] = idx;
            return idx;
        }

        private int RegisterNumFmt(string formatCode)
        {
            if (_numFmtIds.TryGetValue(formatCode, out int existing))
            {
                return existing;
            }

            int id = _nextCustomNumFmtId++;
            _numFmtIds[formatCode] = id;
            _customNumFmts.Add((id, formatCode));
            return id;
        }

        private int GetOrAddXf(
            int numFmtId,
            int fontId,
            int fillId,
            int borderId,
            string? horizontal,
            string? vertical,
            bool wrapText)
        {
            string key = string.Format(
                CultureInfo.InvariantCulture,
                "{0}|{1}|{2}|{3}|{4}|{5}|{6}",
                numFmtId,
                fontId,
                fillId,
                borderId,
                horizontal ?? string.Empty,
                vertical ?? string.Empty,
                wrapText ? "1" : "0");

            if (_xfKeyToIndex.TryGetValue(key, out int existing))
            {
                return existing;
            }

            int idx = _xfs.Count;
            _xfs.Add(new XfDef(numFmtId, fontId, fillId, borderId, horizontal, vertical, wrapText));
            _xfKeyToIndex[key] = idx;
            return idx;
        }

        private static string NormalizeExcelDateFormatCode(string dotNetOrExcelFormat) =>
            dotNetOrExcelFormat
                .Replace("MMMM", "mmmm", StringComparison.Ordinal)
                .Replace("MMM", "mmm", StringComparison.Ordinal)
                .Replace("MM", "mm", StringComparison.Ordinal)
                .Replace("HH", "hh", StringComparison.Ordinal);

        private sealed record XfDef(
            int NumFmtId,
            int FontId,
            int FillId,
            int BorderId,
            string? Horizontal,
            string? Vertical,
            bool WrapText);
    }
}
