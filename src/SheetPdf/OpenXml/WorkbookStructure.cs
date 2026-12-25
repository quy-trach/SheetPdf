using System.Globalization;
using System.Xml.Linq;

namespace SheetPdf.OpenXml;

internal enum OpenXmlCellKind
{
    Empty = 0,
    Text = 1,
    Number = 2,
    DateTime = 3,
    Boolean = 4,
    Error = 5
}

internal sealed record WorksheetDescriptor(
    string Name,
    int SheetId,
    string RelationshipId,
    string PartPath,
    bool IsHidden = false);

internal sealed record ParsedCell(
    CellAddress Address,
    int StyleIndex,
    OpenXmlCellKind Kind,
    string RawText,
    double? NumericValue,
    DateTime? DateTimeValue,
    bool? BooleanValue,
    string? Formula,
    int? SharedStringIndex);

/// <summary>
/// Resolves workbook sheets, relationship targets, shared strings, styles, and cell values from an <see cref="XlsxPackage"/>.
/// </summary>
internal sealed class WorkbookStructure
{
    private readonly List<WorksheetDescriptor> _worksheets;
    private readonly List<WorksheetDescriptor> _visibleWorksheets;

    private WorkbookStructure(
        XlsxPackage package,
        string workbookPartPath,
        List<WorksheetDescriptor> worksheets,
        SharedStringTable sharedStrings,
        StyleSheetInfo styles,
        string sharedStringsPartPath)
    {
        Package = package;
        WorkbookPartPath = workbookPartPath;
        _worksheets = worksheets;
        _visibleWorksheets = worksheets.Where(w => !w.IsHidden).ToList();
        SharedStrings = sharedStrings;
        Styles = styles;
        SharedStringsPartPath = sharedStringsPartPath;
    }

    public XlsxPackage Package { get; }

    public string WorkbookPartPath { get; }

    public IReadOnlyList<WorksheetDescriptor> Worksheets => _worksheets;

    public IReadOnlyList<WorksheetDescriptor> VisibleWorksheets => _visibleWorksheets;

    public SharedStringTable SharedStrings { get; }

    public StyleSheetInfo Styles { get; }

    public string SharedStringsPartPath { get; }

    public static WorkbookStructure Load(XlsxPackage package)
    {
        ArgumentNullException.ThrowIfNull(package);

        string workbookPartPath = package.ResolveWorkbookPartPath();
        XDocument workbookDoc = package.LoadPartXml(workbookPartPath)
            ?? throw new InvalidDataException($"Missing '{workbookPartPath}' in .xlsx package.");

        string workbookRelsPath = XlsxPackage.GetRelsPathForPart(workbookPartPath);
        Dictionary<string, (string Type, string TargetPartPath)> relMap = LoadRelationships(package, workbookRelsPath);

        string workbookDir = GetParentFolderPrefix(workbookPartPath);
        string sharedStringsPath = string.Concat(workbookDir, "sharedStrings.xml");
        string stylesPath = string.Concat(workbookDir, "styles.xml");

        foreach ((string type, string targetPartPath) in relMap.Values)
        {
            if (OpenXmlNamespaces.IsOfficeRelationshipType(type, "sharedStrings"))
            {
                sharedStringsPath = targetPartPath;
            }
            else if (OpenXmlNamespaces.IsOfficeRelationshipType(type, "styles"))
            {
                stylesPath = targetPartPath;
            }
        }

        List<WorksheetDescriptor> sheets = [];
        XNamespace mainNs = OpenXmlNamespaces.GetSpreadsheetNamespace(workbookDoc.Root);

        XElement? sheetsEl = workbookDoc.Root?.Element(mainNs + "sheets");
        if (sheetsEl is not null)
        {
            foreach (XElement sheetEl in sheetsEl.Elements(mainNs + "sheet"))
            {
                string name = sheetEl.Attribute("name")?.Value ?? string.Empty;
                string sheetIdText = sheetEl.Attribute("sheetId")?.Value ?? "0";
                _ = int.TryParse(sheetIdText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int sheetId);

                string? state = sheetEl.Attribute("state")?.Value;
                bool isHidden =
                    string.Equals(state, "hidden", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(state, "veryHidden", StringComparison.OrdinalIgnoreCase);

                string relId = OpenXmlNamespaces.GetRelationshipId(sheetEl) ?? string.Empty;
                if (relMap.TryGetValue(relId, out (string Type, string TargetPartPath) target) &&
                    OpenXmlNamespaces.IsOfficeRelationshipType(target.Type, "worksheet") &&
                    package.HasPart(target.TargetPartPath))
                {
                    sheets.Add(new WorksheetDescriptor(name, sheetId, relId, target.TargetPartPath, isHidden));
                }
            }
        }

        SharedStringTable sharedStrings = SharedStringTable.Load(package, sharedStringsPath, mainNs);
        StyleSheetInfo styles = StyleSheetInfo.Load(package, stylesPath);

        return new WorkbookStructure(package, workbookPartPath, sheets, sharedStrings, styles, sharedStringsPath);
    }

    public static Dictionary<string, (string Type, string TargetPartPath)> LoadRelationships(
        XlsxPackage package,
        string relsPartPath)
    {
        Dictionary<string, (string Type, string TargetPartPath)> map = new(StringComparer.Ordinal);
        XDocument? relsDoc = package.LoadPartXml(relsPartPath);
        if (relsDoc?.Root is null)
        {
            return map;
        }

        XNamespace pkgRelNs = OpenXmlNamespaces.PackageRelationships;
        foreach (XElement rel in relsDoc.Root.Elements(pkgRelNs + "Relationship"))
        {
            string? id = rel.Attribute("Id")?.Value;
            string? type = rel.Attribute("Type")?.Value;
            string? target = rel.Attribute("Target")?.Value;
            string? targetMode = rel.Attribute("TargetMode")?.Value;

            if (string.IsNullOrEmpty(id) ||
                string.IsNullOrEmpty(type) ||
                string.IsNullOrEmpty(target) ||
                string.Equals(targetMode, "External", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            string resolved = XlsxPackage.ResolveRelativePath(relsPartPath, target);
            map[id] = (type, resolved);
        }

        return map;
    }

    public WorksheetDescriptor GetWorksheet(string? sheetName = null, int sheetIndex = 0)
    {
        if (_worksheets.Count == 0)
        {
            throw new InvalidDataException("Workbook does not contain any worksheets.");
        }

        if (!string.IsNullOrWhiteSpace(sheetName))
        {
            WorksheetDescriptor? match = _worksheets.FirstOrDefault(w =>
                string.Equals(w.Name, sheetName, StringComparison.OrdinalIgnoreCase));

            return match ?? throw new ArgumentException($"Worksheet '{sheetName}' was not found.", nameof(sheetName));
        }

        if (sheetIndex < 0 || sheetIndex >= _worksheets.Count)
        {
            throw new ArgumentOutOfRangeException(nameof(sheetIndex), sheetIndex, "Worksheet index is out of range.");
        }

        return _worksheets[sheetIndex];
    }

    public Dictionary<CellAddress, ParsedCell> ReadWorksheetCells(WorksheetDescriptor worksheet)
    {
        ArgumentNullException.ThrowIfNull(worksheet);

        XDocument sheetDoc = Package.LoadPartXml(worksheet.PartPath, preserveWhitespace: true)
            ?? throw new InvalidDataException($"Worksheet part '{worksheet.PartPath}' was not found.");

        Dictionary<CellAddress, ParsedCell> cells = [];
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(sheetDoc.Root);
        XElement? sheetData = sheetDoc.Root?.Element(ns + "sheetData");
        if (sheetData is null)
        {
            return cells;
        }

        int fallbackRow = 0;
        foreach (XElement rowEl in sheetData.Elements(ns + "row"))
        {
            string? rowAttr = rowEl.Attribute("r")?.Value;
            int rowNumber = int.TryParse(rowAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedRow)
                ? parsedRow
                : fallbackRow + 1;
            fallbackRow = rowNumber;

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

                ParsedCell cell = ParseCellElement(cEl, address);
                cells[address] = cell;
            }
        }

        return cells;
    }

    internal ParsedCell ParseCellElement(XElement cellElement, CellAddress address)
    {
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(cellElement);

        string? styleAttr = cellElement.Attribute("s")?.Value;
        int styleIndex = int.TryParse(styleAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedStyle)
            ? parsedStyle
            : 0;

        string? typeAttr = cellElement.Attribute("t")?.Value;
        string? formula = cellElement.Element(ns + "f")?.Value;
        XElement? vEl = cellElement.Element(ns + "v");
        string? rawVal = vEl?.Value;

        if (string.Equals(typeAttr, "s", StringComparison.Ordinal))
        {
            if (int.TryParse(rawVal, NumberStyles.Integer, CultureInfo.InvariantCulture, out int sstIndex))
            {
                string text = SharedStrings.GetTextOrEmpty(sstIndex);
                return new ParsedCell(address, styleIndex, OpenXmlCellKind.Text, text, null, null, null, formula, sstIndex);
            }

            return new ParsedCell(address, styleIndex, OpenXmlCellKind.Empty, string.Empty, null, null, null, formula, null);
        }

        if (string.Equals(typeAttr, "inlineStr", StringComparison.Ordinal))
        {
            XElement? isEl = cellElement.Element(ns + "is");
            string text = isEl is not null ? SharedStringItem.ParseElement(isEl).LogicalText : string.Empty;
            return new ParsedCell(address, styleIndex, OpenXmlCellKind.Text, text, null, null, null, formula, null);
        }

        if (string.Equals(typeAttr, "str", StringComparison.Ordinal))
        {
            string text = rawVal ?? string.Empty;
            return new ParsedCell(address, styleIndex, OpenXmlCellKind.Text, text, null, null, null, formula, null);
        }

        if (string.Equals(typeAttr, "b", StringComparison.Ordinal))
        {
            bool boolVal = string.Equals(rawVal, "1", StringComparison.Ordinal) ||
                           string.Equals(rawVal, "true", StringComparison.OrdinalIgnoreCase);
            return new ParsedCell(
                address,
                styleIndex,
                OpenXmlCellKind.Boolean,
                boolVal ? "TRUE" : "FALSE",
                null,
                null,
                boolVal,
                formula,
                null);
        }

        if (string.Equals(typeAttr, "e", StringComparison.Ordinal))
        {
            return new ParsedCell(
                address,
                styleIndex,
                OpenXmlCellKind.Error,
                rawVal ?? string.Empty,
                null,
                null,
                null,
                formula,
                null);
        }

        // Default ("n" or omitted): numeric or date serial
        if (string.IsNullOrWhiteSpace(rawVal))
        {
            return new ParsedCell(address, styleIndex, OpenXmlCellKind.Empty, string.Empty, null, null, null, formula, null);
        }

        if (double.TryParse(rawVal, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out double num))
        {
            if (Styles.IsDateStyle(styleIndex) && IsValidOaDate(num))
            {
                DateTime dt = DateTime.FromOADate(num);
                return new ParsedCell(
                    address,
                    styleIndex,
                    OpenXmlCellKind.DateTime,
                    dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
                    num,
                    dt,
                    null,
                    formula,
                    null);
            }

            return new ParsedCell(address, styleIndex, OpenXmlCellKind.Number, rawVal, num, null, null, formula, null);
        }

        return new ParsedCell(address, styleIndex, OpenXmlCellKind.Text, rawVal, null, null, null, formula, null);
    }

    private static bool IsValidOaDate(double serial) =>
        serial is > -657435.0 and < 2958466.0;

    private static string GetParentFolderPrefix(string partPath)
    {
        string normalized = XlsxPackage.NormalizePartPath(partPath);
        int lastSlash = normalized.LastIndexOf('/');
        return lastSlash >= 0 ? normalized[..(lastSlash + 1)] : string.Empty;
    }
}
