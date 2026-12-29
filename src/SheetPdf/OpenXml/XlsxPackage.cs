using System.Buffers;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace SheetPdf.OpenXml;

/// <summary>
/// In-memory OpenXML (<c>.xlsx</c>) ZIP package loader and saver with Zip-Bomb and XML XXE protection.
/// Preserves all untouched binary and XML parts byte-for-byte on round-trip save.
/// </summary>
internal sealed class XlsxPackage
{
    public const long DefaultMaxDecompressedBytes = 128L * 1024 * 1024; // 128 MB

    private const string OfficeDocumentRelType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
    private const string StrictOfficeDocumentRelType =
        "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument";

    private static readonly UTF8Encoding Utf8NoBom = new(encoderShouldEmitUTF8Identifier: false);

    private readonly List<string> _entryOrder;
    private readonly Dictionary<string, byte[]> _parts;

    private XlsxPackage(List<string> entryOrder, Dictionary<string, byte[]> parts)
    {
        _entryOrder = entryOrder;
        _parts = parts;
    }

    public IReadOnlyList<string> PartNames => _entryOrder;

    public static XlsxPackage Load(string filePath, long maxDecompressedBytes = DefaultMaxDecompressedBytes)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        using FileStream fs = new(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        return Load(fs, maxDecompressedBytes);
    }

    public static XlsxPackage Load(byte[] bytes, long maxDecompressedBytes = DefaultMaxDecompressedBytes)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        using MemoryStream ms = new(bytes, writable: false);
        return Load(ms, maxDecompressedBytes);
    }

    public static XlsxPackage Load(Stream stream, long maxDecompressedBytes = DefaultMaxDecompressedBytes)
    {
        ArgumentNullException.ThrowIfNull(stream);
        if (maxDecompressedBytes <= 0)
        {
            throw new ArgumentOutOfRangeException(
                nameof(maxDecompressedBytes),
                maxDecompressedBytes,
                "Maximum decompressed byte limit must be positive.");
        }

        using ZipArchive archive = new(stream, ZipArchiveMode.Read, leaveOpen: true);

        List<string> order = new(archive.Entries.Count);
        Dictionary<string, byte[]> parts = new(archive.Entries.Count, StringComparer.OrdinalIgnoreCase);

        long totalBytesRead = 0;
        byte[] buffer = ArrayPool<byte>.Shared.Rent(16 * 1024);
        try
        {
            foreach (ZipArchiveEntry entry in archive.Entries)
            {
                string normalizedPath = NormalizePartPath(entry.FullName);

                // Skip pure directory entries inside zip
                if (normalizedPath.Length == 0 || normalizedPath.EndsWith('/'))
                {
                    continue;
                }

                using Stream entryStream = entry.Open();
                using MemoryStream partBuffer = new();

                int bytesRead;
                while ((bytesRead = entryStream.Read(buffer, 0, buffer.Length)) > 0)
                {
                    totalBytesRead += bytesRead;
                    if (totalBytesRead > maxDecompressedBytes)
                    {
                        throw new InvalidDataException(
                            $"Decompressed .xlsx content exceeded the safety limit of {maxDecompressedBytes} bytes.");
                    }

                    partBuffer.Write(buffer, 0, bytesRead);
                }

                if (!parts.ContainsKey(normalizedPath))
                {
                    order.Add(normalizedPath);
                }

                parts[normalizedPath] = partBuffer.ToArray();
            }
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer);
        }

        XlsxPackage pkg = new(order, parts);
        string workbookPath = pkg.ResolveWorkbookPartPath();

        if (!parts.ContainsKey("[Content_Types].xml") || !pkg.HasPart(workbookPath))
        {
            throw new InvalidDataException("The archive is not a valid OpenXML .xlsx workbook.");
        }

        return pkg;
    }

    public static XmlReaderSettings CreateSecureXmlReaderSettings() =>
        new()
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            IgnoreComments = false,
            IgnoreProcessingInstructions = false,
            CheckCharacters = true
        };

    public static string NormalizePartPath(string partPath)
    {
        ArgumentNullException.ThrowIfNull(partPath);
        string slashNormalized = partPath.Replace('\\', '/').TrimStart('/');
        return slashNormalized;
    }

    public static string GetRelsPathForPart(string partPath)
    {
        string normalized = NormalizePartPath(partPath);
        if (normalized.Length == 0)
        {
            return "_rels/.rels";
        }

        int lastSlash = normalized.LastIndexOf('/');
        if (lastSlash < 0)
        {
            return string.Concat("_rels/", normalized, ".rels");
        }

        string dir = normalized[..lastSlash];
        string fileName = normalized[(lastSlash + 1)..];
        return string.Concat(dir, "/_rels/", fileName, ".rels");
    }

    public string ResolveWorkbookPartPath()
    {
        XDocument? rootRels = LoadPartXml("_rels/.rels");
        if (rootRels?.Root is not null)
        {
            XNamespace pkgRelNs = OpenXmlNamespaces.PackageRelationships;
            foreach (XElement rel in rootRels.Root.Elements(pkgRelNs + "Relationship"))
            {
                string? type = rel.Attribute("Type")?.Value;
                string? target = rel.Attribute("Target")?.Value;
                if (!string.IsNullOrEmpty(target) &&
                    (string.Equals(type, OfficeDocumentRelType, StringComparison.OrdinalIgnoreCase) ||
                     string.Equals(type, StrictOfficeDocumentRelType, StringComparison.OrdinalIgnoreCase)))
                {
                    string resolved = ResolveRelativePath("_rels/.rels", target);
                    if (HasPart(resolved))
                    {
                        return resolved;
                    }
                }
            }
        }

        return "xl/workbook.xml";
    }

    public static string ResolveRelativePath(string sourcePartPath, string targetPath)
    {
        string normalizedTarget = targetPath.Replace('\\', '/');
        if (normalizedTarget.StartsWith('/'))
        {
            return normalizedTarget.TrimStart('/');
        }

        string normalizedSource = NormalizePartPath(sourcePartPath);
        int lastSlash = normalizedSource.LastIndexOf('/');
        string baseDir = lastSlash >= 0 ? normalizedSource[..lastSlash] : string.Empty;

        // If source is inside a _rels folder (e.g., xl/_rels/workbook.xml.rels), step out of _rels
        if (baseDir.EndsWith("/_rels", StringComparison.OrdinalIgnoreCase))
        {
            baseDir = baseDir[..^6];
        }
        else if (baseDir.Equals("_rels", StringComparison.OrdinalIgnoreCase))
        {
            baseDir = string.Empty;
        }

        string combined = baseDir.Length > 0 ? string.Concat(baseDir, "/", normalizedTarget) : normalizedTarget;
        string[] rawSegments = combined.Split('/', StringSplitOptions.RemoveEmptyEntries);
        List<string> stack = new(rawSegments.Length);

        foreach (string seg in rawSegments)
        {
            if (seg == ".")
            {
                continue;
            }

            if (seg == "..")
            {
                if (stack.Count > 0)
                {
                    stack.RemoveAt(stack.Count - 1);
                }

                continue;
            }

            stack.Add(seg);
        }

        return string.Join('/', stack);
    }

    public bool HasPart(string partPath) => _parts.ContainsKey(NormalizePartPath(partPath));

    public byte[]? GetPartBytes(string partPath) =>
        _parts.TryGetValue(NormalizePartPath(partPath), out byte[]? data) ? data : null;

    public XDocument? LoadPartXml(string partPath, bool preserveWhitespace = false)
    {
        byte[]? bytes = GetPartBytes(partPath);
        if (bytes is null)
        {
            return null;
        }

        using MemoryStream ms = new(bytes, writable: false);
        using XmlReader reader = XmlReader.Create(ms, CreateSecureXmlReaderSettings());
        LoadOptions options = preserveWhitespace ? LoadOptions.PreserveWhitespace : LoadOptions.None;
        return XDocument.Load(reader, options);
    }

    public void EnsureContentTypeOverride(string partPath, string contentType)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(partPath);
        ArgumentException.ThrowIfNullOrWhiteSpace(contentType);

        string normalized = NormalizePartPath(partPath);
        string partNameAttr = string.Concat("/", normalized);

        XNamespace ctNs = OpenXmlNamespaces.ContentTypes;
        XDocument ctDoc = LoadPartXml("[Content_Types].xml")
            ?? new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), new XElement(ctNs + "Types"));

        XElement root = ctDoc.Root ?? throw new InvalidDataException("Invalid [Content_Types].xml root.");
        bool exists = root.Elements(ctNs + "Override").Any(el =>
            string.Equals(el.Attribute("PartName")?.Value, partNameAttr, StringComparison.OrdinalIgnoreCase));

        if (!exists)
        {
            root.Add(new XElement(
                ctNs + "Override",
                new XAttribute("PartName", partNameAttr),
                new XAttribute("ContentType", contentType)));
            SetPartXml("[Content_Types].xml", ctDoc);
        }
    }

    public string EnsureRelationship(string ownerPartPath, string relationshipType, string targetPartPath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(relationshipType);
        ArgumentException.ThrowIfNullOrWhiteSpace(targetPartPath);

        string relsPath = GetRelsPathForPart(ownerPartPath);
        XNamespace pkgRelNs = OpenXmlNamespaces.PackageRelationships;
        XDocument relsDoc = LoadPartXml(relsPath)
            ?? new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), new XElement(pkgRelNs + "Relationships"));

        XElement root = relsDoc.Root ?? throw new InvalidDataException($"Invalid '{relsPath}' root.");

        string normalizedTarget = NormalizePartPath(targetPartPath);
        HashSet<string> usedIds = new(StringComparer.OrdinalIgnoreCase);

        foreach (XElement rel in root.Elements(pkgRelNs + "Relationship"))
        {
            string? id = rel.Attribute("Id")?.Value;
            if (!string.IsNullOrEmpty(id))
            {
                usedIds.Add(id);
            }

            string? existingTarget = rel.Attribute("Target")?.Value;
            string? existingType = rel.Attribute("Type")?.Value;
            if (!string.IsNullOrEmpty(existingTarget) &&
                string.Equals(existingType, relationshipType, StringComparison.OrdinalIgnoreCase))
            {
                string resolvedExisting = ResolveRelativePath(relsPath, existingTarget);
                if (string.Equals(resolvedExisting, normalizedTarget, StringComparison.OrdinalIgnoreCase))
                {
                    return id ?? "rId1";
                }
            }
        }

        int counter = 1;
        string newId;
        do
        {
            newId = string.Concat("rId", counter.ToString(CultureInfo.InvariantCulture));
            counter++;
        }
        while (usedIds.Contains(newId));

        string relativeTarget = MakeRelativeTarget(ownerPartPath, normalizedTarget);
        root.Add(new XElement(
            pkgRelNs + "Relationship",
            new XAttribute("Id", newId),
            new XAttribute("Type", relationshipType),
            new XAttribute("Target", relativeTarget)));

        SetPartXml(relsPath, relsDoc);
        return newId;
    }

    private static string MakeRelativeTarget(string ownerPartPath, string normalizedTargetPartPath)
    {
        string normalizedOwner = NormalizePartPath(ownerPartPath);
        int lastSlash = normalizedOwner.LastIndexOf('/');
        if (lastSlash < 0)
        {
            return normalizedTargetPartPath;
        }

        string ownerDirPrefix = string.Concat(normalizedOwner[..(lastSlash + 1)]);
        if (normalizedTargetPartPath.StartsWith(ownerDirPrefix, StringComparison.OrdinalIgnoreCase))
        {
            return normalizedTargetPartPath[ownerDirPrefix.Length..];
        }

        return string.Concat("/", normalizedTargetPartPath);
    }

    public void SetPartBytes(string partPath, byte[] bytes)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        string normalized = NormalizePartPath(partPath);
        if (!_parts.ContainsKey(normalized))
        {
            _entryOrder.Add(normalized);
        }

        _parts[normalized] = bytes;
    }

    public void SetPartXml(string partPath, XDocument document)
    {
        ArgumentNullException.ThrowIfNull(document);

        document.Declaration ??= new XDeclaration("1.0", "UTF-8", "yes");

        using MemoryStream ms = new();
        XmlWriterSettings writerSettings = new()
        {
            Encoding = Utf8NoBom,
            Indent = false,
            OmitXmlDeclaration = false,
            CloseOutput = false
        };

        using (XmlWriter writer = XmlWriter.Create(ms, writerSettings))
        {
            document.Save(writer);
        }

        SetPartBytes(partPath, ms.ToArray());
    }

    public bool RemovePart(string partPath)
    {
        string normalized = NormalizePartPath(partPath);
        if (!_parts.Remove(normalized))
        {
            return false;
        }

        for (int i = 0; i < _entryOrder.Count; i++)
        {
            if (string.Equals(_entryOrder[i], normalized, StringComparison.OrdinalIgnoreCase))
            {
                _entryOrder.RemoveAt(i);
                break;
            }
        }

        return true;
    }

    public XlsxPackage Clone()
    {
        List<string> clonedOrder = new(_entryOrder);
        Dictionary<string, byte[]> clonedParts = new(_parts.Count, StringComparer.OrdinalIgnoreCase);

        foreach (KeyValuePair<string, byte[]> kvp in _parts)
        {
            byte[] copy = new byte[kvp.Value.Length];
            Buffer.BlockCopy(kvp.Value, 0, copy, 0, kvp.Value.Length);
            clonedParts[kvp.Key] = copy;
        }

        return new XlsxPackage(clonedOrder, clonedParts);
    }

    public void Save(string filePath, CompressionLevel compressionLevel = CompressionLevel.Optimal)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        string? dir = Path.GetDirectoryName(Path.GetFullPath(filePath));
        if (!string.IsNullOrEmpty(dir))
        {
            Directory.CreateDirectory(dir);
        }

        using FileStream fs = new(filePath, FileMode.Create, FileAccess.Write, FileShare.None);
        Save(fs, compressionLevel);
    }

    public void Save(Stream outputStream, CompressionLevel compressionLevel = CompressionLevel.Optimal)
    {
        ArgumentNullException.ThrowIfNull(outputStream);
        using ZipArchive archive = new(outputStream, ZipArchiveMode.Create, leaveOpen: true);

        foreach (string partName in _entryOrder)
        {
            if (!_parts.TryGetValue(partName, out byte[]? data))
            {
                continue;
            }

            ZipArchiveEntry entry = archive.CreateEntry(partName, compressionLevel);
            using Stream entryStream = entry.Open();
            entryStream.Write(data, 0, data.Length);
        }
    }

    public byte[] ToBytes(CompressionLevel compressionLevel = CompressionLevel.Optimal)
    {
        using MemoryStream ms = new();
        Save(ms, compressionLevel);
        return ms.ToArray();
    }
}
