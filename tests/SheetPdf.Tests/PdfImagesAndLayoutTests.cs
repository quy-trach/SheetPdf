using System.Buffers.Binary;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using SheetPdf.Pdf;

namespace SheetPdf.Tests;

public sealed class PdfImagesAndLayoutTests
{
    [Fact]
    public void PngDecoder_SupportsRgbaPaethAlpha_OpaqueRgbaOptimization_IndexedTrns_AndDeduplication()
    {
        // 1. 4x4 RGBA PNG with semi-transparent pixels using Paeth filter (type 4)
        byte[] rgbaPixels = new byte[4 * 4 * 4];
        for (int y = 0; y < 4; y++)
        {
            for (int x = 0; x < 4; x++)
            {
                int off = ((y * 4) + x) * 4;
                rgbaPixels[off] = (byte)(x * 60);      // R
                rgbaPixels[off + 1] = (byte)(y * 60);  // G
                rgbaPixels[off + 2] = 200;             // B
                rgbaPixels[off + 3] = (x + y) == 0 ? (byte)0 : (byte)180; // Transparent corner + translucent body
            }
        }

        byte[] rgbaPng = EncodeTestPng(4, 4, colorType: 6, rgbaPixels, filterType: 4);
        PdfImage alphaImg = PdfImage.FromBytes(rgbaPng);

        Assert.Equal(4, alphaImg.PixelWidth);
        Assert.Equal(4, alphaImg.PixelHeight);
        Assert.True(alphaImg.HasTransparency);
        Assert.Equal(PdfImageColorSpace.DeviceRGB, alphaImg.Decoded.ColorSpace);
        Assert.Equal(0, alphaImg.Decoded.AlphaMaskPayload![0]);
        Assert.Equal(180, alphaImg.Decoded.AlphaMaskPayload![1]);
        Assert.Equal(180, alphaImg.Decoded.ColorPayload[(3 * 3)]); // x=3,y=0 -> R = 180

        // 2. Opaque RGBA PNG (every pixel A=255) must NOT emit an unnecessary /SMask
        byte[] opaqueRgba = new byte[2 * 2 * 4];
        for (int i = 0; i < 4; i++)
        {
            opaqueRgba[i * 4] = 30;
            opaqueRgba[(i * 4) + 1] = 80;
            opaqueRgba[(i * 4) + 2] = 150;
            opaqueRgba[(i * 4) + 3] = 255;
        }

        PdfImage opaqueImg = PdfImage.FromBytes(EncodeTestPng(2, 2, colorType: 6, opaqueRgba, filterType: 1));
        Assert.False(opaqueImg.HasTransparency);

        // 3. Indexed Palette (colorType 3) + tRNS alpha chunk
        byte[] palette = [255, 0, 0, 0, 128, 255]; // Index 0 = Red, Index 1 = SkyBlue
        byte[] trns = [0, 255];                    // Index 0 = Transparent, Index 1 = Opaque
        byte[] indexedRows = [0, 1, 1, 0];         // 2x2 pixels
        byte[] indexedPng = EncodeTestPng(2, 2, colorType: 3, indexedRows, filterType: 0, palette, trns);
        PdfImage indexedImg = PdfImage.FromBytes(indexedPng);

        Assert.True(indexedImg.HasTransparency);
        Assert.Equal(0, indexedImg.Decoded.AlphaMaskPayload![0]);
        Assert.Equal(255, indexedImg.Decoded.AlphaMaskPayload![1]);
        Assert.Equal(0, indexedImg.Decoded.ColorPayload[3]);   // pixel 1 R
        Assert.Equal(128, indexedImg.Decoded.ColorPayload[4]); // pixel 1 G
        Assert.Equal(255, indexedImg.Decoded.ColorPayload[5]); // pixel 1 B

        // 4. Shared PdfImage reused across 2 pages is embedded ONCE (1 RGB Image + 1 SMask = 2 /Subtype /Image objects)
        byte[] pdfBytes = PdfDocument.Create(pdf =>
        {
            pdf.AddPage().DrawImage(alphaImg, 36, 36, 48, 48);
            pdf.AddPage().DrawImageFit(alphaImg, 36, 36, 100, 50, PdfTextAlignment.Right);
        }).ToBytes();

        string latin1 = Encoding.Latin1.GetString(pdfBytes);
        Assert.Contains("/SMask ", latin1, StringComparison.Ordinal);
        Assert.Equal(2, Regex.Count(latin1, @"/Subtype /Image"));
        AssertValidXrefTable(pdfBytes);
    }

    [Fact]
    public void JpegDecoder_ParsesRgbAndAdobeCmykHeaders_AndRejectsUnsupportedFormats()
    {
        // Minimal valid JPEG structure with APP0 + SOF0 (width=320, height=240, 3 components RGB) + EOI
        byte[] rgbJpeg = BuildMinimalJpegHeaderBytes(width: 320, height: 240, components: 3, includeAdobeApp14: false);
        PdfImage jpegImg = PdfImage.FromBytes(rgbJpeg);

        Assert.Equal(320, jpegImg.PixelWidth);
        Assert.Equal(240, jpegImg.PixelHeight);
        Assert.False(jpegImg.HasTransparency);
        Assert.Equal(PdfImageColorSpace.DeviceRGB, jpegImg.Decoded.ColorSpace);

        byte[] pdfBytes = PdfDocument.Create(pdf =>
        {
            pdf.AddPage().DrawImage(jpegImg, 36, 36, 160, 120);
        }).ToBytes();

        string latin1 = Encoding.Latin1.GetString(pdfBytes);
        Assert.Contains("/Filter /DCTDecode", latin1, StringComparison.Ordinal);
        Assert.Contains("/Width 320 /Height 240 /ColorSpace /DeviceRGB", latin1, StringComparison.Ordinal);
        AssertValidXrefTable(pdfBytes);

        // Adobe CMYK JPEG sets /Decode [1 0 1 0 1 0 1 0]
        byte[] cmykJpeg = BuildMinimalJpegHeaderBytes(width: 100, height: 50, components: 4, includeAdobeApp14: true);
        PdfImage cmykImg = PdfImage.FromBytes(cmykJpeg);
        Assert.Equal(PdfImageColorSpace.DeviceCMYK, cmykImg.Decoded.ColorSpace);
        Assert.True(cmykImg.Decoded.InvertCmykDecode);

        string cmykPdf = Encoding.Latin1.GetString(PdfDocument.Create(pdf =>
        {
            pdf.AddPage().DrawImage(cmykImg, 36, 36, 50, 25);
        }).ToBytes());
        Assert.Contains("/ColorSpace /DeviceCMYK /BitsPerComponent 8 /Decode [1 0 1 0 1 0 1 0] /Filter /DCTDecode", cmykPdf, StringComparison.Ordinal);

        // Reject unsupported format (GIF) cleanly
        Assert.Throws<NotSupportedException>(() => PdfImage.FromBytes("GIF89a......"u8.ToArray()));
    }

    [Fact]
    public void TextWrapper_HandlesExplicitNewlines_CjkNaturalBreaks_ClosingPunctuation_AndLongTokens()
    {
        // Fixed 10pt-per-char mock measurement for deterministic wrapping checks
        static double FixedWidth(string s)
        {
            int count = 0;
            foreach (Rune _ in s.EnumerateRunes())
            {
                count++;
            }

            return count * 10.0;
        }

        // 1. Explicit newlines & blank line preserved
        IReadOnlyList<string> explicitLines = PdfTextWrapper.Wrap("Line 1\r\n\r\nLine 3", 200, FixedWidth);
        Assert.Equal(["Line 1", string.Empty, "Line 3"], explicitLines);

        // 2. Word boundary wrapping
        IReadOnlyList<string> wrappedWords = PdfTextWrapper.Wrap("Alpha Beta Gamma Delta", 110, FixedWidth);
        Assert.Equal(["Alpha Beta", "Gamma Delta"], wrappedWords);

        // 3. CJK natural character wrapping: closing '）' never starts a line AND opening '（' never dangles at line end
        IReadOnlyList<string> cjkLines = PdfTextWrapper.Wrap("財務部（專用）報表", 40, FixedWidth);
        Assert.True(cjkLines.Count >= 2);
        foreach (string line in cjkLines)
        {
            Assert.False(line.StartsWith('）'), $"Closing CJK punctuation must not start a wrapped line: '{line}'");
            Assert.False(line.EndsWith('（'), $"Opening CJK punctuation must not dangle at end of a wrapped line: '{line}'");
        }

        // 4. Unbreakable long token breaks cleanly by Rune without infinite loop
        IReadOnlyList<string> longToken = PdfTextWrapper.Wrap("ABCDEFGHIJ", 35, FixedWidth);
        Assert.Equal(["ABC", "DEF", "GHI", "J"], longToken);
    }

    [Fact]
    public void LayoutDocument_AutoPaginatesTableWithRepeatingHeaders_ExactPageNumbers_AndZeroTrailingBlankPage()
    {
        var table = new PdfTable { RepeatHeader = true, MinRowHeight = 22 };
        table
            .AddColumn("#", width: 36, alignment: PdfTextAlignment.Center)
            .AddColumn("Description", weight: 3.0)
            .AddColumn("Amount", width: 90, alignment: PdfTextAlignment.Right);

        for (int i = 1; i <= 55; i++)
        {
            table.AddRow(
                i.ToString(CultureInfo.InvariantCulture),
                $"Enterprise line item #{i} with automatic multi-line wrapping description for pagination test",
                (i * 125_000).ToString("#,##0", CultureInfo.InvariantCulture));
        }

        var layout = PdfLayoutDocument.Create(doc =>
        {
            doc.PaperSize = PaperSize.A4;
            doc.Orientation = PageOrientation.Portrait;
            doc.CompressStreams = false;
            doc.HeaderLeft = "SheetPdf Automated Pagination Test";
            doc.FooterLeft = "Confidential";
            doc.FooterRight = "Page {Page} / {TotalPages}";

            doc.AddHeading("Monthly Ledger Report");
            doc.AddTable(table);
            // Trailing page break at end of document MUST NOT emit a blank trailing page!
            doc.AddPageBreak();
        });

        PdfDocument built = layout.Build();
        Assert.InRange(built.Pages.Count, 2, 5);

        byte[] pdfBytes = built.ToBytes();
        AssertValidXrefTable(pdfBytes);

        string raw = Encoding.Latin1.GetString(pdfBytes);
        int totalPages = built.Pages.Count;

        // Every page must contain exact "Page X / N" footer and repeated header caption "Description"
        for (int p = 1; p <= totalPages; p++)
        {
            Assert.Contains($"(Page {p} / {totalPages}) Tj", raw, StringComparison.Ordinal);
        }

        Assert.Equal(totalPages, Regex.Count(raw, @"\(Description\) Tj"));
    }

    [Fact]
    public void VisualCheck_GeneratesThreePageBilingualReportWithTransparentPngLogoAndRepeatingTableHeader()
    {
        string repoRoot = FindRepoRoot();
        string outputPath = Path.Combine(repoRoot, "artifacts", "visual-check", "step2_4_images_multipage_report.pdf");

        // Build a crisp 96x96 transparent PNG geometric corporate emblem (circle + white "S" motif on transparent bg).
        PdfImage logoPng = PdfImage.FromBytes(CreateCorporateEmblemTransparentPng(96, 96));
        Assert.True(logoPng.HasTransparency);

        // Configure Unicode FontRegistry when Windows fonts are present (gracefully falls back to Standard-14 on fontless Linux).
        FontRegistry? fonts = null;
        string? primaryFamily = null;
        const string arial = @"C:\Windows\Fonts\arial.ttf";
        const string arialBold = @"C:\Windows\Fonts\arialbd.ttf";
        const string msjh = @"C:\Windows\Fonts\msjh.ttc";

        if (File.Exists(arial) && File.Exists(arialBold) && File.Exists(msjh))
        {
            fonts = new FontRegistry()
                .AddFont(arial)
                .AddFont(arialBold)
                .AddFont(msjh)
                .SetFallbackOrder("Arial", "Microsoft JhengHei");
            primaryFamily = "Arial";
        }

        var table = new PdfTable
        {
            RepeatHeader = true,
            MinRowHeight = 20,
            BorderColor = PdfColor.LightGray,
            BorderWidth = 0.5
        };

        table
            .AddColumn("STT", width: 34, alignment: PdfTextAlignment.Center)
            .AddColumn("Mã NV", width: 58, alignment: PdfTextAlignment.Center)
            .AddColumn(fonts is not null ? "Họ và tên / 員工姓名" : "Employee Name", weight: 1.8)
            .AddColumn(fonts is not null ? "Nội dung chi tiết / 備註說明" : "Description", weight: 2.8)
            .AddColumn(fonts is not null ? "Số tiền (VNĐ)" : "Amount", width: 88, alignment: PdfTextAlignment.Right);

        string[] sampleNames = fonts is not null
            ? [
                "Nguyễn Văn An (阮文安)",
                "Trần Thị Minh Thư (陳氏明書)",
                "Lê Hoàng Phúc (黎黃福)",
                "Phạm Quỳnh Anh (范瓊英)",
                "Võ Đức Trọng (武德重)"
              ]
            : ["Nguyen Van An", "Tran Thi Minh Thu", "Le Hoang Phuc", "Pham Quynh Anh", "Vo Duc Trong"];

        string[] sampleNotes = fonts is not null
            ? [
                "Công tác phí tháng 12 — Nhà máy Bình Dương（平陽廠出差費）",
                "Phụ cấp tăng ca đêm & hỗ trợ đi lại（夜班加班及交通津貼）",
                "Mua sắm vật tư hiệu chuẩn thiết bị CNC tại xưởng cơ khí chính xác",
                "Thanh toán chi phí kiểm định an toàn lao động định kỳ quý IV（第四季安全檢驗）"
              ]
            : [
                "Business travel allowance — Binh Duong manufacturing plant",
                "Night shift overtime and transportation support allowance",
                "Procurement of CNC calibration supplies for precision workshop",
                "Quarterly workplace safety inspection and certification fee"
              ];

        long grandTotal = 0;
        for (int i = 1; i <= 48; i++)
        {
            long amount = (1_250_000L) + ((i % 7) * 350_000L);
            grandTotal += amount;
            table.AddRow(
                i.ToString(CultureInfo.InvariantCulture),
                string.Create(CultureInfo.InvariantCulture, $"VN-{i:D4}"),
                sampleNames[(i - 1) % sampleNames.Length],
                sampleNotes[(i - 1) % sampleNotes.Length],
                amount.ToString("#,##0", CultureInfo.InvariantCulture));
        }

        // Grand Total row using ColSpan = 4
        table.AddRow(
            [
                new PdfTableCell(fonts is not null ? "TỔNG CỘNG THANH TOÁN / 應付總計 (VNĐ)" : "GRAND TOTAL (VND)")
                {
                    ColSpan = 4,
                    Alignment = PdfTextAlignment.Right,
                    Bold = true,
                    TextColor = PdfColor.Navy
                },
                new PdfTableCell(grandTotal.ToString("#,##0", CultureInfo.InvariantCulture))
                {
                    Alignment = PdfTextAlignment.Right,
                    Bold = true,
                    TextColor = PdfColor.Navy
                }
            ],
            rowBackground: PdfColor.FromHex("#E9EFF7"),
            minHeight: 24);

        var layout = PdfLayoutDocument.Create(doc =>
        {
            doc.PaperSize = PaperSize.A4;
            doc.Orientation = PageOrientation.Portrait;
            doc.Margins = new PdfMargins(32, 32, 32, 32);
            doc.Fonts = fonts;
            doc.DefaultFontFamily = primaryFamily;
            doc.SubsetFonts = true;
            doc.Metadata.Title = "SheetPdf v0.2.0-alpha — Multi-Page Bilingual Report";
            doc.Metadata.Author = "Quy Doan";

            doc.FooterLeft = fonts is not null
                ? "SheetPdf v0.2.0-alpha  |  Báo cáo tổng hợp đa ngôn ngữ / 雙語綜合報表"
                : "SheetPdf v0.2.0-alpha  |  Multi-Page Layout Report";
            doc.FooterRight = fonts is not null
                ? "Trang {Page} / {TotalPages}"
                : "Page {Page} / {TotalPages}";

            // Top Banner with Transparent PNG Logo composited smoothly onto Navy background!
            doc.AddCustomBlock(62, (canvas, left, top, width) =>
            {
                canvas.FillRectangle(left, top, width, 62, PdfColor.Navy);
                canvas.DrawImage(logoPng, left + 10, top + 9, 44, 44);

                string title = fonts is not null
                    ? "BÁO CÁO CHI PHÍ ĐỊNH KỲ / 定期費用明細表"
                    : "PERIODIC EXPENSE SUMMARY REPORT";
                string subtitle = fonts is not null
                    ? "Logo PNG nền trong suốt (/SMask)  •  Bảng 48 dòng tự ngắt trang  •  Lặp tiêu đề  •  Đánh số Trang X / Y"
                    : "Transparent PNG Logo (/SMask)  |  48-Row Auto-Paginated Table  |  Repeating Header";

                if (fonts is not null)
                {
                    canvas.DrawText(title, left + 64, top + 28, 14, fonts, primaryFamily, bold: true, color: PdfColor.White);
                    canvas.DrawText(subtitle, left + 64, top + 47, 8.8, fonts, primaryFamily, color: PdfColor.LightGray);
                }
                else
                {
                    canvas.DrawText(title, left + 64, top + 28, 14, PdfStandardFont.HelveticaBold, PdfColor.White);
                    canvas.DrawText(subtitle, left + 64, top + 47, 8.8, PdfStandardFont.Helvetica, PdfColor.LightGray);
                }
            }, spaceAfter: 10);

            doc.AddParagraph(
                fonts is not null
                    ? "Tài liệu kiểm định hoàn tất Giai đoạn 2 (v0.2.0-alpha): 100% Pure C# (.NET 10, 0 thư viện ngoài). Kiểm tra đồng thời ảnh PNG có kênh trong suốt (/SMask), tự động xuống dòng chữ Việt–Trung, tự tách bảng sang nhiều trang A4 kèm lặp tiêu đề cột và đánh số trang."
                    : "Phase 2 (v0.2.0-alpha) verification report: 100% Pure C# (.NET 10, zero external packages), testing transparent PNG /SMask, word-wrap, multi-page repeating headers, and Page X / Y footers.",
                fontSize: 9.2,
                color: PdfColor.DarkGray,
                spaceAfter: 8);

            doc.AddTable(table);
        });

        PdfDocument built = layout.Build();
        Assert.True(built.Pages.Count >= 2, $"Expected multi-page layout (>= 2 pages), got {built.Pages.Count}.");

        built.Save(outputPath);
        byte[] saved = File.ReadAllBytes(outputPath);
        AssertValidXrefTable(saved);
        Assert.True(saved.Length < 200_000, $"Expected compact multi-page PDF < 200 KB, got {saved.Length:N0} bytes.");
    }

    [Fact]
    public void AuditEdgeCases_CorruptPngOverflow_OrderIndependentAdobeJpeg_LayoutValidation_AndDeterminism()
    {
        // 1. Corrupt PNG with width = 0x80000000 throws InvalidDataException (never OverflowException)
        using var badPng = new MemoryStream();
        badPng.Write([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
        byte[] badIhdr = new byte[13];
        BinaryPrimitives.WriteUInt32BigEndian(badIhdr.AsSpan(0, 4), 0x80000000u);
        BinaryPrimitives.WriteUInt32BigEndian(badIhdr.AsSpan(4, 4), 10u);
        badIhdr[8] = 8;
        badIhdr[9] = 2;
        WritePngChunk(badPng, "IHDR", badIhdr);
        WritePngChunk(badPng, "IEND", []);
        Assert.Throws<InvalidDataException>(() => PdfImage.FromBytes(badPng.ToArray()));

        // 2. JPEG where APP14 Adobe marker appears AFTER SOF0 still sets InvertCmykDecode
        using var postSofJpeg = new MemoryStream();
        postSofJpeg.Write([0xFF, 0xD8]);
        ushort sofLen = 8 + (3 * 4);
        postSofJpeg.Write([0xFF, 0xC0, (byte)(sofLen >> 8), (byte)(sofLen & 0xFF), 8, 0, 16, 0, 16, 4]);
        for (byte c = 1; c <= 4; c++)
        {
            postSofJpeg.Write([c, 0x11, 0x00]);
        }

        postSofJpeg.Write([0xFF, 0xEE, 0x00, 0x0E]);
        postSofJpeg.Write("Adobe"u8);
        postSofJpeg.Write([0x00, 0x64, 0x00, 0x00, 0x00, 0x00, 0x00]); // transform = 0 (CMYK)
        postSofJpeg.Write([0xFF, 0xD9]);

        PdfImage postSofImg = PdfImage.FromBytes(postSofJpeg.ToArray());
        Assert.Equal(PdfImageColorSpace.DeviceCMYK, postSofImg.Decoded.ColorSpace);
        Assert.True(postSofImg.Decoded.InvertCmykDecode);

        // 3. Eager layout parameter validation + deterministic repeated Build()
        var layout = new PdfLayoutDocument();
        Assert.Throws<ArgumentOutOfRangeException>(() => layout.AddHeading("Bad", fontSize: 0));
        Assert.Throws<ArgumentOutOfRangeException>(() => layout.AddImage(postSofImg, width: -10));
        Assert.Throws<ArgumentOutOfRangeException>(() => layout.AddHorizontalRule(thickness: 0));

        layout.HeaderHeight = -5;
        Assert.Throws<InvalidOperationException>(() => layout.Build());

        layout.HeaderHeight = 0;
        layout.AddParagraph("Deterministic Build Test");
        Assert.Equal(layout.ToBytes(), layout.ToBytes());
    }

    private static void AssertValidXrefTable(byte[] pdfBytes)
    {
        string latin1 = Encoding.Latin1.GetString(pdfBytes);
        Match startXrefMatch = Regex.Match(latin1, @"startxref\n(\d+)\n%%EOF\n$");
        Assert.True(startXrefMatch.Success);

        int xrefOffset = int.Parse(startXrefMatch.Groups[1].Value, CultureInfo.InvariantCulture);
        Assert.Equal("xref\n", Encoding.ASCII.GetString(pdfBytes, xrefOffset, 5));

        int headerEnd = latin1.IndexOf('\n', xrefOffset + 5);
        string[] rangeParts = latin1.Substring(xrefOffset + 5, headerEnd - (xrefOffset + 5)).Split(' ');
        int entryCount = int.Parse(rangeParts[1], CultureInfo.InvariantCulture);

        int cursor = headerEnd + 1 + 20;
        for (int objId = 1; objId < entryCount; objId++)
        {
            string entryLine = Encoding.ASCII.GetString(pdfBytes, cursor, 20);
            int objOffset = int.Parse(entryLine.AsSpan(0, 10), CultureInfo.InvariantCulture);
            string expectedPrefix = string.Create(CultureInfo.InvariantCulture, $"{objId} 0 obj\n");
            Assert.Equal(expectedPrefix, Encoding.ASCII.GetString(pdfBytes, objOffset, expectedPrefix.Length));
            cursor += 20;
        }
    }

    /// <summary>
    /// Generates a crisp transparent RGBA PNG corporate emblem (teal/gold circular badge with inner white diamond)
    /// in pure C# with anti-aliased alpha edges to visually verify PDF /SMask compositing over colored banners.
    /// </summary>
    private static byte[] CreateCorporateEmblemTransparentPng(int width, int height)
    {
        byte[] rgba = new byte[width * height * 4];
        double cx = (width - 1) / 2.0;
        double cy = (height - 1) / 2.0;
        double outerR = Math.Min(width, height) * 0.46;
        double ringR = Math.Min(width, height) * 0.37;

        for (int y = 0; y < height; y++)
        {
            for (int x = 0; x < width; x++)
            {
                double dx = x - cx;
                double dy = y - cy;
                double dist = Math.Sqrt((dx * dx) + (dy * dy));
                int off = ((y * width) + x) * 4;

                if (dist > outerR + 1.0)
                {
                    // Fully transparent outside circle
                    rgba[off] = 0;
                    rgba[off + 1] = 0;
                    rgba[off + 2] = 0;
                    rgba[off + 3] = 0;
                    continue;
                }

                // Soft anti-aliased edge
                double edgeAlpha = dist > outerR - 1.0
                    ? Math.Clamp((outerR + 1.0 - dist) / 2.0, 0.0, 1.0)
                    : 1.0;

                if (dist > ringR)
                {
                    // Gold outer ring (#F4B400)
                    rgba[off] = 244;
                    rgba[off + 1] = 180;
                    rgba[off + 2] = 0;
                    rgba[off + 3] = (byte)Math.Round(edgeAlpha * 255);
                }
                else
                {
                    // Inside badge: crisp white stylized document + grid lines over bright cyan-blue (#2F75B5)
                    bool inDoc = Math.Abs(dx) <= width * 0.17 && Math.Abs(dy) <= height * 0.21;
                    bool isGridLine = inDoc && (Math.Abs(dy + (height * 0.06)) < 2.2 || Math.Abs(dy - (height * 0.06)) < 2.2);

                    if (inDoc && !isGridLine)
                    {
                        rgba[off] = 255;
                        rgba[off + 1] = 255;
                        rgba[off + 2] = 255;
                        rgba[off + 3] = 255;
                    }
                    else
                    {
                        rgba[off] = 47;
                        rgba[off + 1] = 117;
                        rgba[off + 2] = 181;
                        rgba[off + 3] = (byte)Math.Round(edgeAlpha * 240);
                    }
                }
            }
        }

        return EncodeTestPng(width, height, colorType: 6, rgba, filterType: 4);
    }

    private static byte[] EncodeTestPng(
        int width,
        int height,
        byte colorType,
        byte[] rawPixels,
        byte filterType,
        byte[]? palette = null,
        byte[]? trns = null)
    {
        int bpp = colorType switch
        {
            0 or 3 => 1,
            2 => 3,
            4 => 2,
            6 => 4,
            _ => throw new ArgumentOutOfRangeException(nameof(colorType))
        };

        int rowBytes = width * bpp;
        byte[] filtered = new byte[height * (rowBytes + 1)];
        byte[] prevRow = new byte[rowBytes];

        for (int y = 0; y < height; y++)
        {
            int srcOff = y * rowBytes;
            int dstOff = y * (rowBytes + 1);
            filtered[dstOff] = filterType;

            for (int x = 0; x < rowBytes; x++)
            {
                byte raw = rawPixels[srcOff + x];
                byte a = x >= bpp ? rawPixels[srcOff + x - bpp] : (byte)0;
                byte b = prevRow[x];
                byte c = x >= bpp ? prevRow[x - bpp] : (byte)0;

                byte pred = filterType switch
                {
                    0 => 0,
                    1 => a,
                    2 => b,
                    3 => (byte)((a + b) >> 1),
                    4 => Paeth(a, b, c),
                    _ => 0
                };

                filtered[dstOff + 1 + x] = unchecked((byte)(raw - pred));
            }

            Buffer.BlockCopy(rawPixels, srcOff, prevRow, 0, rowBytes);
        }

        byte[] idat;
        using (var ms = new MemoryStream())
        {
            using (var zlib = new ZLibStream(ms, CompressionLevel.Optimal, leaveOpen: true))
            {
                zlib.Write(filtered);
            }

            idat = ms.ToArray();
        }

        using var png = new MemoryStream();
        png.Write([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);

        byte[] ihdr = new byte[13];
        BinaryPrimitives.WriteUInt32BigEndian(ihdr.AsSpan(0, 4), (uint)width);
        BinaryPrimitives.WriteUInt32BigEndian(ihdr.AsSpan(4, 4), (uint)height);
        ihdr[8] = 8; // bitDepth
        ihdr[9] = colorType;
        WritePngChunk(png, "IHDR", ihdr);

        if (palette is not null)
        {
            WritePngChunk(png, "PLTE", palette);
        }

        if (trns is not null)
        {
            WritePngChunk(png, "tRNS", trns);
        }

        WritePngChunk(png, "IDAT", idat);
        WritePngChunk(png, "IEND", []);

        return png.ToArray();
    }

    private static byte Paeth(byte a, byte b, byte c)
    {
        int p = a + b - c;
        int pa = Math.Abs(p - a);
        int pb = Math.Abs(p - b);
        int pc = Math.Abs(p - c);
        if (pa <= pb && pa <= pc)
        {
            return a;
        }

        return pb <= pc ? b : c;
    }

    private static void WritePngChunk(Stream s, string type, byte[] data)
    {
        Span<byte> lenBytes = stackalloc byte[4];
        BinaryPrimitives.WriteUInt32BigEndian(lenBytes, (uint)data.Length);
        s.Write(lenBytes);

        byte[] typeBytes = Encoding.ASCII.GetBytes(type);
        s.Write(typeBytes);
        s.Write(data);

        // Minimal CRC32 over type + data
        uint crc = ComputeCrc32(typeBytes, data);
        Span<byte> crcBytes = stackalloc byte[4];
        BinaryPrimitives.WriteUInt32BigEndian(crcBytes, crc);
        s.Write(crcBytes);
    }

    private static uint ComputeCrc32(byte[] typeBytes, byte[] data)
    {
        uint crc = 0xFFFFFFFF;
        foreach (byte b in typeBytes)
        {
            crc = UpdateCrc(crc, b);
        }

        foreach (byte b in data)
        {
            crc = UpdateCrc(crc, b);
        }

        return crc ^ 0xFFFFFFFF;
    }

    private static uint UpdateCrc(uint crc, byte b)
    {
        crc ^= b;
        for (int k = 0; k < 8; k++)
        {
            crc = (crc & 1) != 0 ? (crc >> 1) ^ 0xEDB88320u : (crc >> 1);
        }

        return crc;
    }

    private static byte[] BuildMinimalJpegHeaderBytes(int width, int height, byte components, bool includeAdobeApp14)
    {
        using var ms = new MemoryStream();
        ms.Write([0xFF, 0xD8]); // SOI

        if (includeAdobeApp14)
        {
            // APP14 Adobe marker (length = 14) with color transform = 2 (YCCK)
            ms.Write([0xFF, 0xEE, 0x00, 0x0E]);
            ms.Write("Adobe"u8);
            ms.Write([0x00, 0x64, 0x00, 0x00, 0x00, 0x00, 0x02]);
        }

        // SOF0 header: length = 8 + 3 * components
        ushort sofLen = (ushort)(8 + (3 * components));
        ms.Write([0xFF, 0xC0, (byte)(sofLen >> 8), (byte)(sofLen & 0xFF)]);
        ms.WriteByte(8); // 8-bit precision
        ms.WriteByte((byte)(height >> 8));
        ms.WriteByte((byte)(height & 0xFF));
        ms.WriteByte((byte)(width >> 8));
        ms.WriteByte((byte)(width & 0xFF));
        ms.WriteByte(components);
        for (byte c = 1; c <= components; c++)
        {
            ms.Write([c, 0x11, 0x00]);
        }

        ms.Write([0xFF, 0xD9]); // EOI
        return ms.ToArray();
    }

    private static string FindRepoRoot()
    {
        DirectoryInfo? dir = new(AppContext.BaseDirectory);
        while (dir is not null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "SheetPdf.sln")))
            {
                return dir.FullName;
            }

            dir = dir.Parent;
        }

        throw new DirectoryNotFoundException("Could not locate SheetPdf.sln.");
    }
}
