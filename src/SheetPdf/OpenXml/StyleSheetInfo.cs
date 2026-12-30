using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace SheetPdf.OpenXml;

/// <summary>
/// Parses <c>xl/styles.xml</c> number formats and cell style indexes (<c>cellXfs</c>)
/// to identify date/time and text-formatted cells accurately.
/// </summary>
internal sealed class StyleSheetInfo
{
    public const string DefaultPartPath = "xl/styles.xml";

    private readonly Dictionary<int, string> _customNumberFormats = [];
    private readonly List<int> _cellXfNumFmtIds = [];
    private readonly List<bool> _cellXfIsDate = [];

    public int CellStyleCount => _cellXfNumFmtIds.Count;

    public static StyleSheetInfo Load(XlsxPackage package, string partPath = DefaultPartPath)
    {
        ArgumentNullException.ThrowIfNull(package);
        StyleSheetInfo styles = new();

        XDocument? doc = package.LoadPartXml(partPath);
        if (doc?.Root is null)
        {
            return styles;
        }

        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root);

        XElement? numFmtsEl = doc.Root.Element(ns + "numFmts");
        if (numFmtsEl is not null)
        {
            foreach (XElement fmtEl in numFmtsEl.Elements(ns + "numFmt"))
            {
                string? idText = fmtEl.Attribute("numFmtId")?.Value;
                string? code = fmtEl.Attribute("formatCode")?.Value;
                if (int.TryParse(idText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) &&
                    code is not null)
                {
                    styles._customNumberFormats[id] = code;
                }
            }
        }

        List<int> cellStyleXfNumFmtIds = [];
        XElement? cellStyleXfsEl = doc.Root.Element(ns + "cellStyleXfs");
        if (cellStyleXfsEl is not null)
        {
            foreach (XElement styleXfEl in cellStyleXfsEl.Elements(ns + "xf"))
            {
                string? styleNumFmtText = styleXfEl.Attribute("numFmtId")?.Value;
                int styleNumFmtId = int.TryParse(styleNumFmtText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedStyleId)
                    ? parsedStyleId
                    : 0;
                cellStyleXfNumFmtIds.Add(styleNumFmtId);
            }
        }

        XElement? cellXfsEl = doc.Root.Element(ns + "cellXfs");
        if (cellXfsEl is not null)
        {
            foreach (XElement xfEl in cellXfsEl.Elements(ns + "xf"))
            {
                string? xfIdText = xfEl.Attribute("xfId")?.Value;
                int inheritedNumFmtId =
                    int.TryParse(xfIdText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int xfId) &&
                    xfId >= 0 && xfId < cellStyleXfNumFmtIds.Count
                        ? cellStyleXfNumFmtIds[xfId]
                        : 0;

                string? applyNumFmtAttr = xfEl.Attribute("applyNumberFormat")?.Value;
                bool applyDisabled =
                    string.Equals(applyNumFmtAttr, "0", StringComparison.Ordinal) ||
                    string.Equals(applyNumFmtAttr, "false", StringComparison.OrdinalIgnoreCase);

                string? numFmtIdText = xfEl.Attribute("numFmtId")?.Value;
                int numFmtId;
                if (!applyDisabled &&
                    int.TryParse(numFmtIdText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedId))
                {
                    numFmtId = parsedId;
                }
                else
                {
                    numFmtId = inheritedNumFmtId;
                }

                styles._cellXfNumFmtIds.Add(numFmtId);
                styles._cellXfIsDate.Add(styles.IsDateNumberFormatId(numFmtId));
            }
        }

        return styles;
    }

    public static bool IsBuiltInDateFormatId(int numFmtId) =>
        numFmtId is (>= 14 and <= 22) or (>= 27 and <= 36) or (>= 45 and <= 47) or (>= 50 and <= 58);

    public static bool IsDateFormatCode(string? formatCode)
    {
        if (string.IsNullOrWhiteSpace(formatCode))
        {
            return false;
        }

        // Inspect only the first (positive/primary) format section before any unquoted ';'
        // (e.g., "yyyy/mm/dd;@" -> "yyyy/mm/dd")
        StringBuilder cleaned = new(formatCode.Length);
        bool inQuotes = false;
        bool inBrackets = false;

        for (int i = 0; i < formatCode.Length; i++)
        {
            char ch = formatCode[i];

            if (inQuotes)
            {
                if (ch == '"')
                {
                    inQuotes = false;
                }

                continue;
            }

            if (inBrackets)
            {
                if (ch == ']')
                {
                    inBrackets = false;
                }

                continue;
            }

            if (ch == '"')
            {
                inQuotes = true;
                continue;
            }

            if (ch == '[')
            {
                inBrackets = true;
                continue;
            }

            // Skip escaped literal character (\- or \/ or \* padding)
            if (ch is '\\' or '_' or '*')
            {
                i++;
                continue;
            }

            if (ch == ';')
            {
                break;
            }

            cleaned.Append(char.ToLowerInvariant(ch));
        }

        string candidate = cleaned.ToString();
        if (candidate.Length == 0 || candidate.Contains("general", StringComparison.Ordinal))
        {
            return false;
        }

        // If numeric placeholders (#, 0, ?) appear alongside non-date tokens, it's numeric
        if (candidate.IndexOfAny(['#', '?']) >= 0)
        {
            return false;
        }

        foreach (char ch in candidate)
        {
            if (ch is 'y' or 'd' or 'h' or 's')
            {
                return true;
            }
        }

        // Standalone 'm' without y/d/h/s (e.g. "mm") is month
        return candidate.Contains('m', StringComparison.Ordinal) &&
               !candidate.Contains('0', StringComparison.Ordinal);
    }

    public int GetNumberFormatId(int styleIndex) =>
        styleIndex >= 0 && styleIndex < _cellXfNumFmtIds.Count ? _cellXfNumFmtIds[styleIndex] : 0;

    public string? GetCustomNumberFormatCode(int styleIndex)
    {
        int numFmtId = GetNumberFormatId(styleIndex);
        return _customNumberFormats.TryGetValue(numFmtId, out string? code) ? code : null;
    }

    public bool IsDateStyle(int styleIndex) =>
        styleIndex >= 0 && styleIndex < _cellXfIsDate.Count && _cellXfIsDate[styleIndex];

    public bool IsTextStyle(int styleIndex)
    {
        int numFmtId = GetNumberFormatId(styleIndex);
        if (numFmtId == 49)
        {
            return true;
        }

        return _customNumberFormats.TryGetValue(numFmtId, out string? code) &&
               string.Equals(code.Trim(), "@", StringComparison.Ordinal);
    }

    public void RegisterDynamicStyle(int styleIndex, int numFmtId, string? customFormatCode)
    {
        if (customFormatCode is not null)
        {
            _customNumberFormats[numFmtId] = customFormatCode;
        }

        while (_cellXfNumFmtIds.Count <= styleIndex)
        {
            _cellXfNumFmtIds.Add(0);
            _cellXfIsDate.Add(false);
        }

        _cellXfNumFmtIds[styleIndex] = numFmtId;
        _cellXfIsDate[styleIndex] = IsDateNumberFormatId(numFmtId);
    }

    private bool IsDateNumberFormatId(int numFmtId)
    {
        if (IsBuiltInDateFormatId(numFmtId))
        {
            return true;
        }

        return _customNumberFormats.TryGetValue(numFmtId, out string? code) && IsDateFormatCode(code);
    }
}
