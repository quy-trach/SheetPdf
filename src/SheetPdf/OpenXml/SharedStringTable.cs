using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace SheetPdf.OpenXml;

/// <summary>
/// Represents a single formatted text fragment (<c>&lt;r&gt;</c>) inside an OpenXML rich-text string item.
/// </summary>
internal sealed class RichTextRun
{
    public RichTextRun(string text, XElement? runProperties = null)
    {
        Text = text ?? string.Empty;
        RunProperties = runProperties is not null ? new XElement(runProperties) : null;
    }

    public string Text { get; set; }

    public XElement? RunProperties { get; }

    public RichTextRun Clone() => new(Text, RunProperties);
}

/// <summary>
/// Represents a single <c>&lt;si&gt;</c> entry in <c>xl/sharedStrings.xml</c> (either plain text or multi-run rich text).
/// East Asian phonetic annotations (<c>&lt;rPh&gt;</c> / <c>&lt;phoneticPr&gt;</c>) are ignored during text extraction.
/// </summary>
internal sealed class SharedStringItem
{
    private readonly List<RichTextRun>? _runs;
    private readonly string _plainText;

    private SharedStringItem(string plainText, List<RichTextRun>? runs)
    {
        _plainText = plainText;
        _runs = runs;
    }

    public bool IsRichText => _runs is not null;

    public IReadOnlyList<RichTextRun> Runs => (IReadOnlyList<RichTextRun>?)_runs ?? [];

    public string LogicalText
    {
        get
        {
            if (_runs is null)
            {
                return _plainText;
            }

            if (_runs.Count == 0)
            {
                return string.Empty;
            }

            if (_runs.Count == 1)
            {
                return _runs[0].Text;
            }

            StringBuilder sb = new();
            foreach (RichTextRun run in _runs)
            {
                sb.Append(run.Text);
            }

            return sb.ToString();
        }
    }

    public static SharedStringItem FromPlainText(string text) =>
        new(text ?? string.Empty, null);

    public static SharedStringItem FromRuns(IEnumerable<RichTextRun> runs)
    {
        ArgumentNullException.ThrowIfNull(runs);
        List<RichTextRun> list = runs.Select(r => r.Clone()).ToList();
        return new SharedStringItem(string.Empty, list);
    }

    public static SharedStringItem ParseElement(XElement siOrInlineElement)
    {
        ArgumentNullException.ThrowIfNull(siOrInlineElement);
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(siOrInlineElement);

        // Direct <t> child (ignoring <rPh><t>...</t></rPh> phonetic readings)
        XElement? directText = siOrInlineElement.Element(ns + "t");
        List<XElement> runElements = siOrInlineElement.Elements(ns + "r").ToList();

        if (runElements.Count > 0)
        {
            List<RichTextRun> runs = new(runElements.Count);
            foreach (XElement rEl in runElements)
            {
                XElement? rPr = rEl.Element(ns + "rPr");
                string runText = rEl.Element(ns + "t")?.Value ?? string.Empty;
                runs.Add(new RichTextRun(runText, rPr));
            }

            return new SharedStringItem(string.Empty, runs);
        }

        return new SharedStringItem(directText?.Value ?? string.Empty, null);
    }

    public XElement ToXElement() => ToXElement(OpenXmlNamespaces.Main);

    public XElement ToXElement(XNamespace ns)
    {
        XElement si = new(ns + "si");

        if (_runs is null)
        {
            si.Add(CreateTextElement(_plainText, ns));
            return si;
        }

        foreach (RichTextRun run in _runs)
        {
            XElement rEl = new(ns + "r");
            if (run.RunProperties is not null)
            {
                rEl.Add(new XElement(run.RunProperties));
            }

            rEl.Add(CreateTextElement(run.Text, ns));
            si.Add(rEl);
        }

        return si;
    }

    internal static XElement CreateTextElement(string text, XNamespace? ns = null)
    {
        XNamespace targetNs = ns ?? OpenXmlNamespaces.Main;
        XElement t = new(targetNs + "t", text);
        if (NeedsPreserveSpace(text))
        {
            t.SetAttributeValue(XNamespace.Xml + "space", "preserve");
        }

        return t;
    }

    internal static bool NeedsPreserveSpace(string text)
    {
        if (string.IsNullOrEmpty(text))
        {
            return false;
        }

        if (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]))
        {
            return true;
        }

        foreach (char ch in text)
        {
            if (ch is '\n' or '\r' or '\t')
            {
                return true;
            }
        }

        return text.Contains("  ", StringComparison.Ordinal);
    }
}

/// <summary>
/// Reader and writer for <c>xl/sharedStrings.xml</c>.
/// </summary>
internal sealed class SharedStringTable
{
    public const string DefaultPartPath = "xl/sharedStrings.xml";
    private const string SharedStringsContentType =
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";

    private readonly List<SharedStringItem> _items = [];
    private readonly Dictionary<string, int> _plainIndexLookup = new(StringComparer.Ordinal);
    private XNamespace _spreadsheetNamespace = OpenXmlNamespaces.Main;

    public int Count => _items.Count;

    public IReadOnlyList<SharedStringItem> Items => _items;

    public SharedStringItem this[int index] => _items[index];

    public static SharedStringTable Load(
        XlsxPackage package,
        string partPath = DefaultPartPath,
        XNamespace? fallbackNamespace = null)
    {
        ArgumentNullException.ThrowIfNull(package);
        SharedStringTable table = new()
        {
            _spreadsheetNamespace = fallbackNamespace ?? OpenXmlNamespaces.Main
        };

        // PreserveWhitespace ensures sloppy third-party <t>   </t> (missing xml:space="preserve") keeps spaces
        XDocument? doc = package.LoadPartXml(partPath, preserveWhitespace: true);
        if (doc?.Root is null)
        {
            return table;
        }

        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root);
        table._spreadsheetNamespace = ns;

        foreach (XElement si in doc.Root.Elements(ns + "si"))
        {
            SharedStringItem item = SharedStringItem.ParseElement(si);
            int idx = table._items.Count;
            table._items.Add(item);

            if (!item.IsRichText && !table._plainIndexLookup.ContainsKey(item.LogicalText))
            {
                table._plainIndexLookup[item.LogicalText] = idx;
            }
        }

        return table;
    }

    public string GetTextOrEmpty(int index) =>
        index >= 0 && index < _items.Count ? _items[index].LogicalText : string.Empty;

    public int GetOrAddPlainString(string text)
    {
        string normalized = text ?? string.Empty;
        if (_plainIndexLookup.TryGetValue(normalized, out int existing))
        {
            return existing;
        }

        int index = _items.Count;
        _items.Add(SharedStringItem.FromPlainText(normalized));
        _plainIndexLookup[normalized] = index;
        return index;
    }

    public int AddItem(SharedStringItem item)
    {
        ArgumentNullException.ThrowIfNull(item);
        int index = _items.Count;
        _items.Add(item);

        if (!item.IsRichText && !_plainIndexLookup.ContainsKey(item.LogicalText))
        {
            _plainIndexLookup[item.LogicalText] = index;
        }

        return index;
    }

    public XDocument ToXDocument()
    {
        XNamespace ns = _spreadsheetNamespace;
        string countStr = _items.Count.ToString(CultureInfo.InvariantCulture);

        XElement sst = new(
            ns + "sst",
            new XAttribute("count", countStr),
            new XAttribute("uniqueCount", countStr));

        foreach (SharedStringItem item in _items)
        {
            sst.Add(item.ToXElement(ns));
        }

        return new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), sst);
    }

    public void SaveToPackage(
        XlsxPackage package,
        string partPath = DefaultPartPath,
        string? workbookPartPath = null)
    {
        ArgumentNullException.ThrowIfNull(package);
        bool partAlreadyExists = package.HasPart(partPath);

        if (_items.Count == 0 && !partAlreadyExists)
        {
            return;
        }

        package.SetPartXml(partPath, ToXDocument());

        if (!partAlreadyExists)
        {
            string ownerWorkbook = workbookPartPath ?? package.ResolveWorkbookPartPath();
            string relType = OpenXmlNamespaces.GetRelationshipTypeForNamespace(_spreadsheetNamespace, "sharedStrings");

            package.EnsureContentTypeOverride(partPath, SharedStringsContentType);
            _ = package.EnsureRelationship(ownerWorkbook, relType, partPath);
        }
    }
}
