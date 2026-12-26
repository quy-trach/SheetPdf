using System.Globalization;
using System.Text;
using SheetPdf.Pdf;
using SheetPdf.Pdf.Fonts;

namespace SheetPdf;

/// <summary>
/// Pure C# ISO 32000-1 (<c>%PDF-1.4</c>) PDF document builder supporting multi-page layouts,
/// vector drawing primitives, <c>/FlateDecode</c> stream compression, and exact byte-offset cross-reference tables.
/// </summary>
public sealed class PdfDocument
{
    private readonly List<PdfPageCanvas> _pages = [];

    /// <summary>
    /// Gets the document metadata written to the PDF <c>/Info</c> dictionary.
    /// </summary>
    public PdfMetadata Metadata { get; } = new();

    /// <summary>
    /// Gets or sets a value indicating whether page content streams are compressed with <c>/FlateDecode</c> (zlib).
    /// Defaults to <see langword="true"/>.
    /// </summary>
    public bool CompressStreams { get; set; } = true;

    /// <summary>
    /// Gets or sets a value indicating whether embedded TrueType (<c>.ttf</c>/<c>.ttc</c>) fonts are subsetted
    /// to retain only the glyphs actually used in this document (with recursive composite glyph preservation).
    /// Defaults to <see langword="true"/>. Set to <see langword="false"/> to embed full font payloads.
    /// </summary>
    public bool SubsetFonts { get; set; } = true;

    /// <summary>
    /// Gets the pages added to this document in order.
    /// </summary>
    public IReadOnlyList<PdfPageCanvas> Pages => _pages;

    /// <summary>
    /// Creates a new <see cref="PdfDocument"/> and configures it using the provided builder callback.
    /// </summary>
    /// <param name="configure">Callback invoked to add pages and draw document content.</param>
    /// <returns>The constructed <see cref="PdfDocument"/> ready to save.</returns>
    public static PdfDocument Create(Action<PdfDocument> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);

        var document = new PdfDocument();
        configure(document);
        return document;
    }

    /// <summary>
    /// Appends a new page using a standard paper size and orientation.
    /// </summary>
    public PdfPageCanvas AddPage(
        PaperSize paperSize = PaperSize.A4,
        PageOrientation orientation = PageOrientation.Portrait)
        => AddPage(PdfSize.FromPaperSize(paperSize, orientation));

    /// <summary>
    /// Appends a new page with explicit dimensions in PDF points.
    /// </summary>
    public PdfPageCanvas AddPage(PdfSize size)
    {
        var page = new PdfPageCanvas(size);
        _pages.Add(page);
        return page;
    }

    /// <summary>
    /// Serializes the PDF document to a file path on disk, creating parent directories if needed.
    /// </summary>
    public void Save(string filePath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        ValidateBeforeSave();

        string? directory = Path.GetDirectoryName(Path.GetFullPath(filePath));
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
        }

        using var fs = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None);
        Save(fs);
    }

    /// <summary>
    /// Serializes the PDF document to a byte array in memory.
    /// </summary>
    public byte[] ToBytes()
    {
        using var ms = new MemoryStream();
        Save(ms);
        return ms.ToArray();
    }

    /// <summary>
    /// Serializes the PDF document directly to <paramref name="stream"/>.
    /// Supports non-seekable streams such as HTTP response bodies.
    /// </summary>
    public void Save(Stream stream)
    {
        ArgumentNullException.ThrowIfNull(stream);
        ValidateBeforeSave();

        var writer = new PdfWriter();

        // Reserve core root objects: 1 = Catalog, 2 = Pages tree.
        int catalogId = writer.AllocateObjectId();
        int pagesId = writer.AllocateObjectId();

        // Emit shared Standard-14 font dictionaries (deduplicated and deterministically ordered across all pages).
        var standardFontObjectIds = new Dictionary<PdfStandardFont, int>();
        foreach (PdfPageCanvas page in _pages)
        {
            foreach (PdfStandardFont font in page.UsedStandardFonts.OrderBy(static f => (int)f))
            {
                if (!standardFontObjectIds.ContainsKey(font))
                {
                    string baseFont = PdfStandardFontMetrics.GetBaseFontName(font);
                    string fontDict = string.Create(
                        CultureInfo.InvariantCulture,
                        $"<< /Type /Font /Subtype /Type1 /BaseFont /{baseFont} /Encoding /WinAnsiEncoding >>");
                    standardFontObjectIds[font] = writer.AddObject(fontDict);
                }
            }
        }

        // Deduplicate TrueType fonts across all pages, unioning their used GID -> Unicode maps.
        var trueTypeFontOrder = new List<PdfFont>();
        var mergedTrueTypeGlyphs = new Dictionary<PdfFont, Dictionary<ushort, int>>(ReferenceEqualityComparer.Instance);
        foreach (PdfPageCanvas page in _pages)
        {
            foreach (PdfFont font in page.UsedTrueTypeFonts)
            {
                if (!mergedTrueTypeGlyphs.TryGetValue(font, out Dictionary<ushort, int>? glyphMap))
                {
                    glyphMap = [];
                    mergedTrueTypeGlyphs[font] = glyphMap;
                    trueTypeFontOrder.Add(font);
                }

                foreach (KeyValuePair<ushort, int> kv in page.GetUsedGlyphs(font))
                {
                    if (!glyphMap.TryGetValue(kv.Key, out int existingCp) || (existingCp == 0x00A0 && kv.Value == 0x0020))
                    {
                        glyphMap[kv.Key] = kv.Value;
                    }
                }
            }
        }

        var trueTypeFontObjectIds = new Dictionary<PdfFont, int>(ReferenceEqualityComparer.Instance);
        foreach (PdfFont font in trueTypeFontOrder)
        {
            trueTypeFontObjectIds[font] = PdfFontEmbedder.Embed(
                writer,
                font,
                mergedTrueTypeGlyphs[font],
                CompressStreams,
                SubsetFonts);
        }

        // Deduplicate images across all pages so shared logos/signatures are embedded once.
        var imageObjectIds = new Dictionary<PdfImage, int>(ReferenceEqualityComparer.Instance);
        foreach (PdfPageCanvas page in _pages)
        {
            foreach (PdfImage image in page.UsedImages)
            {
                if (!imageObjectIds.ContainsKey(image))
                {
                    imageObjectIds[image] = EmbedImage(writer, image, CompressStreams);
                }
            }
        }

        // Emit each page and its content stream.
        var pageObjectIds = new List<int>(_pages.Count);
        foreach (PdfPageCanvas page in _pages)
        {
            byte[] contentBytes = page.GetContentBytes();
            int contentId = writer.AddStreamObject(
                extraDictionaryEntries: null,
                payload: contentBytes,
                compress: CompressStreams);

            string resources = BuildPageResources(page, standardFontObjectIds, trueTypeFontObjectIds, imageObjectIds);
            string mediaBox = string.Create(
                CultureInfo.InvariantCulture,
                $"[0 0 {PdfFormatting.FormatNumber(page.Width)} {PdfFormatting.FormatNumber(page.Height)}]");

            string pageDict = string.Create(
                CultureInfo.InvariantCulture,
                $"<< /Type /Page /Parent {pagesId} 0 R /MediaBox {mediaBox} /Resources {resources} /Contents {contentId} 0 R >>");

            pageObjectIds.Add(writer.AddObject(pageDict));
        }

        // Populate Catalog and Pages objects.
        writer.SetObject(catalogId, string.Create(CultureInfo.InvariantCulture, $"<< /Type /Catalog /Pages {pagesId} 0 R >>"));

        var kids = new StringBuilder();
        kids.Append('[');
        for (int i = 0; i < pageObjectIds.Count; i++)
        {
            if (i > 0)
            {
                kids.Append(' ');
            }

            kids.Append(pageObjectIds[i].ToString(CultureInfo.InvariantCulture));
            kids.Append(" 0 R");
        }

        kids.Append(']');

        writer.SetObject(
            pagesId,
            string.Create(CultureInfo.InvariantCulture, $"<< /Type /Pages /Kids {kids} /Count {pageObjectIds.Count} >>"));

        int? infoId = TryEmitMetadataObject(writer, Metadata);
        writer.WriteTo(stream, catalogId, infoId);
    }

    private void ValidateBeforeSave()
    {
        if (_pages.Count == 0)
        {
            throw new InvalidOperationException("A PDF document must contain at least one page before saving.");
        }

        for (int i = 0; i < _pages.Count; i++)
        {
            if (_pages[i].GraphicsStateDepth != 0)
            {
                throw new InvalidOperationException(
                    $"Page {i + 1} has {_pages[i].GraphicsStateDepth} unclosed SaveState() call(s). Every SaveState() must be paired with RestoreState().");
            }
        }
    }

    private static int EmbedImage(PdfWriter writer, PdfImage image, bool compressStreams)
    {
        DecodedPdfImage decoded = image.Decoded;
        string colorSpace = decoded.ColorSpace switch
        {
            PdfImageColorSpace.DeviceGray => "DeviceGray",
            PdfImageColorSpace.DeviceRGB => "DeviceRGB",
            PdfImageColorSpace.DeviceCMYK => "DeviceCMYK",
            _ => "DeviceRGB"
        };

        if (decoded.Format == PdfImageFormat.Jpeg)
        {
            string decodeArray = decoded.InvertCmykDecode ? " /Decode [1 0 1 0 1 0 1 0]" : string.Empty;
            string jpegDict = string.Create(
                CultureInfo.InvariantCulture,
                $"/Type /XObject /Subtype /Image /Width {decoded.Width} /Height {decoded.Height} /ColorSpace /{colorSpace} /BitsPerComponent {decoded.BitsPerComponent}{decodeArray} /Filter /DCTDecode");
            return writer.AddStreamObject(jpegDict, decoded.ColorPayload, compress: false);
        }

        string smaskEntry = string.Empty;
        if (decoded.AlphaMaskPayload is not null)
        {
            string smaskDict = string.Create(
                CultureInfo.InvariantCulture,
                $"/Type /XObject /Subtype /Image /Width {decoded.Width} /Height {decoded.Height} /ColorSpace /DeviceGray /BitsPerComponent 8");
            int smaskId = writer.AddStreamObject(smaskDict, decoded.AlphaMaskPayload, compress: compressStreams);
            smaskEntry = string.Create(CultureInfo.InvariantCulture, $" /SMask {smaskId} 0 R");
        }

        string pngDict = string.Create(
            CultureInfo.InvariantCulture,
            $"/Type /XObject /Subtype /Image /Width {decoded.Width} /Height {decoded.Height} /ColorSpace /{colorSpace} /BitsPerComponent {decoded.BitsPerComponent}{smaskEntry}");
        return writer.AddStreamObject(pngDict, decoded.ColorPayload, compress: compressStreams);
    }

    private static string BuildPageResources(
        PdfPageCanvas page,
        Dictionary<PdfStandardFont, int> standardFontObjectIds,
        Dictionary<PdfFont, int> trueTypeFontObjectIds,
        Dictionary<PdfImage, int> imageObjectIds)
    {
        bool hasFonts = page.UsedStandardFonts.Count > 0 || page.UsedTrueTypeFonts.Count > 0;
        bool hasImages = page.UsedImages.Count > 0;

        if (!hasFonts && !hasImages)
        {
            return "<< >>";
        }

        var sb = new StringBuilder();
        sb.Append("<<");

        if (hasFonts)
        {
            sb.Append(" /Font <<");

            foreach (PdfStandardFont font in page.UsedStandardFonts.OrderBy(static f => (int)f))
            {
                string resName = PdfStandardFontMetrics.GetResourceName(font);
                int objId = standardFontObjectIds[font];
                sb.AppendFormat(CultureInfo.InvariantCulture, " /{0} {1} 0 R", resName, objId);
            }

            foreach (PdfFont font in page.UsedTrueTypeFonts)
            {
                string resName = page.GetTrueTypeFontResourceName(font);
                int objId = trueTypeFontObjectIds[font];
                sb.AppendFormat(CultureInfo.InvariantCulture, " /{0} {1} 0 R", resName, objId);
            }

            sb.Append(" >>");
        }

        if (hasImages)
        {
            sb.Append(" /XObject <<");

            foreach (PdfImage image in page.UsedImages)
            {
                string resName = page.GetImageResourceName(image);
                int objId = imageObjectIds[image];
                sb.AppendFormat(CultureInfo.InvariantCulture, " /{0} {1} 0 R", resName, objId);
            }

            sb.Append(" >>");
        }

        sb.Append(" >>");
        return sb.ToString();
    }

    private static int? TryEmitMetadataObject(PdfWriter writer, PdfMetadata metadata)
    {
        var entries = new StringBuilder();

        AppendMetadataText(entries, "Title", metadata.Title);
        AppendMetadataText(entries, "Author", metadata.Author);
        AppendMetadataText(entries, "Subject", metadata.Subject);
        AppendMetadataText(entries, "Keywords", metadata.Keywords);
        AppendMetadataText(entries, "Creator", metadata.Creator);
        AppendMetadataText(entries, "Producer", metadata.Producer);

        if (metadata.CreationDate.HasValue)
        {
            entries.Append(" /CreationDate ");
            entries.Append(PdfFormatting.FormatPdfDate(metadata.CreationDate.Value));
        }

        if (entries.Length == 0)
        {
            return null;
        }

        return writer.AddObject(string.Create(CultureInfo.InvariantCulture, $"<<{entries} >>"));
    }

    private static void AppendMetadataText(StringBuilder sb, string key, string? value)
    {
        if (string.IsNullOrEmpty(value))
        {
            return;
        }

        sb.Append(" /");
        sb.Append(key);
        sb.Append(' ');
        sb.Append(PdfFormatting.FormatTextString(value));
    }
}
