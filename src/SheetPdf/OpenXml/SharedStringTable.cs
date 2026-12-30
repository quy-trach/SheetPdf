using System.Globalization;
using System.Text;
using System.Xml;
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
        string safeText = SanitizeXmlText(text);
        XElement t = new(targetNs + "t", safeText);
        if (NeedsPreserveSpace(safeText))
        {
            t.SetAttributeValue(XNamespace.Xml + "space", "preserve");
        }

        return t;
    }

    internal static string SanitizeXmlText(string text)
    {
        if (string.IsNullOrEmpty(text))
        {
            return string.Empty;
        }

        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];
            if ((ch < 0x20 && ch is not ('\t' or '\n' or '\r')) || ch is '\uFFFE' or '\uFFFF')
            {
                return RemoveInvalidXmlChars(text, i);
            }
        }

        return text;
    }

    private static string RemoveInvalidXmlChars(string text, int firstInvalidIndex)
    {
        char[] buf = new char[text.Length];
        text.AsSpan(0, firstInvalidIndex).CopyTo(buf);
        int pos = firstInvalidIndex;
        for (int i = firstInvalidIndex + 1; i < text.Length; i++)
        {
            char ch = text[i];
            if ((ch >= 0x20 || ch is '\t' or '\n' or '\r') && ch is not ('\uFFFE' or '\uFFFF'))
            {
                buf[pos++] = ch;
            }
        }

        return new string(buf, 0, pos);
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
    private static readonly UTF8Encoding Utf8NoBom = new(encoderShouldEmitUTF8Identifier: false);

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

        string nsUri = _spreadsheetNamespace.NamespaceName;
        string countStr = _items.Count.ToString(CultureInfo.InvariantCulture);

        using MemoryStream ms = new(Math.Max(1024, _items.Count * 32));
        XmlWriterSettings settings = new()
        {
            Encoding = Utf8NoBom,
            Indent = false,
            OmitXmlDeclaration = false,
            CloseOutput = false
        };

        using (XmlWriter writer = XmlWriter.Create(ms, settings))
        {
            writer.WriteStartDocument(standalone: true);
            writer.WriteStartElement("sst", nsUri);
            writer.WriteAttributeString("count", countStr);
            writer.WriteAttributeString("uniqueCount", countStr);

            for (int i = 0; i < _items.Count; i++)
            {
                SharedStringItem item = _items[i];
                writer.WriteStartElement("si", nsUri);
                if (!item.IsRichText)
                {
                    WriteTextElement(writer, nsUri, item.LogicalText);
                }
                else
                {
                    IReadOnlyList<RichTextRun> runs = item.Runs;
                    for (int r = 0; r < runs.Count; r++)
                    {
                        RichTextRun run = runs[r];
                        writer.WriteStartElement("r", nsUri);
                        if (run.RunProperties is not null)
                        {
                            run.RunProperties.WriteTo(writer);
                        }

                        WriteTextElement(writer, nsUri, run.Text);
                        writer.WriteEndElement();
                    }
                }

                writer.WriteEndElement();
            }

            writer.WriteEndElement();
            writer.WriteEndDocument();
        }

        package.SetPartBytes(partPath, ms.ToArray());

        if (!partAlreadyExists)
        {
            string ownerWorkbook = workbookPartPath ?? package.ResolveWorkbookPartPath();
            string relType = OpenXmlNamespaces.GetRelationshipTypeForNamespace(_spreadsheetNamespace, "sharedStrings");

            package.EnsureContentTypeOverride(partPath, SharedStringsContentType);
            _ = package.EnsureRelationship(ownerWorkbook, relType, partPath);
        }
    }

    private static void WriteTextElement(XmlWriter writer, string nsUri, string text)
    {
        string safeText = SharedStringItem.SanitizeXmlText(text);
        writer.WriteStartElement("t", nsUri);
        if (SharedStringItem.NeedsPreserveSpace(safeText))
        {
            writer.WriteAttributeString("xml", "space", null, "preserve");
        }

        if (safeText.Length > 0)
        {
            writer.WriteString(safeText);
        }

        writer.WriteEndElement();
    }
}
