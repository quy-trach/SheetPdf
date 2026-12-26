using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using SheetPdf.Pdf.Fonts;

namespace SheetPdf.Tests;

public sealed class TrueTypeUnicodeTests
{
    [Fact]
    public void OpenTypeCffSignature_ThrowsClearNotSupportedException()
    {
        byte[] otto = new byte[32];
        Encoding.ASCII.GetBytes("OTTO", otto.AsSpan(0, 4));

        var ex = Assert.Throws<NotSupportedException>(() => PdfFont.FromBytes(otto));
        Assert.Contains("OTTO", ex.Message, StringComparison.Ordinal);
        Assert.Contains(".ttf", ex.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void InvalidOrTruncatedFontBuffers_ThrowInvalidDataException()
    {
        Assert.Throws<InvalidDataException>(() => PdfFont.FromBytes([1, 2, 3, 4]));

        byte[] unknownSig = new byte[32];
        Encoding.ASCII.GetBytes("NOPE", unknownSig.AsSpan(0, 4));
        Assert.Throws<InvalidDataException>(() => PdfFont.FromBytes(unknownSig));
    }

    [Fact]
    public void SyntheticFormat12Font_MapsBmpAndSupplementaryRunes_AndChunksToUnicodeCMapAt100Entries()
    {
        // Build a valid minimal in-memory .ttf with cmap Format 12 covering ASCII, Vietnamese 'ệ' (U+1EC7),
        // Traditional Chinese '發' (U+767C), and Supplementary Plane CJK Ext B (U+20000).
        byte[] syntheticTtf = BuildMinimalFormat12Ttf();
        PdfFont font = PdfFont.FromBytes(syntheticTtf);

        Assert.Equal("SyntheticSans", font.FamilyName);
        Assert.Equal("SyntheticSans-Regular", font.PostScriptName);
        Assert.Equal(1000, font.UnitsPerEm);
        Assert.True(font.HasGlyph('A'));
        Assert.True(font.HasGlyph('\u1EC7')); // ệ
        Assert.True(font.HasGlyph('\u767C')); // 發
        Assert.True(font.HasGlyph(0x20000));  // CJK Extension B supplementary plane

        // Verify /ToUnicode CMap chunks > 100 entries into <= 100-entry beginbfchar blocks
        // and encodes U+20000 as UTF-16BE surrogate pair <D840DC00>.
        var glyphMap = new Dictionary<ushort, int>();
        for (ushort gid = 1; gid <= 250; gid++)
        {
            glyphMap[gid] = gid == 250 ? 0x20000 : (0x0040 + gid);
        }

        string cmapText = Encoding.ASCII.GetString(PdfFontEmbedder.BuildToUnicodeCMap(glyphMap));
        Assert.Contains("100 beginbfchar\n", cmapText, StringComparison.Ordinal);
        Assert.Contains("50 beginbfchar\n", cmapText, StringComparison.Ordinal);
        Assert.Equal(3, Regex.Matches(cmapText, @"beginbfchar\n").Count);
        Assert.Contains("<00FA> <D840DC00>\n", cmapText, StringComparison.Ordinal);

        // Verify PDF embedding works end-to-end with supplementary plane Rune
        var doc = PdfDocument.Create(pdf =>
        {
            pdf.CompressStreams = false;
            PdfPageCanvas p = pdf.AddPage();
            string supp = char.ConvertFromUtf32(0x20000);
            p.DrawText($"A\u1EC7\u767C{supp}", 40, 60, 12, font);
        });

        string rawPdf = Encoding.Latin1.GetString(doc.ToBytes());
        Assert.Contains("/Subtype /Type0", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/Subtype /CIDFontType2", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/Encoding /Identity-H", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/CIDToGIDMap /Identity", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/Length1 ", rawPdf, StringComparison.Ordinal);
        Assert.Contains("<D840DC00>", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void VietnameseNfdToNfc_MultiPageDeduplication_AndExactXref_WorkWithSyntheticFormat4Font()
    {
        // 100% self-contained in-memory TrueType (cmap Format 4) test: runs deterministically
        // on every OS (including fontless Linux/Docker CI containers).
        PdfFont font = PdfFont.FromBytes(BuildMinimalVietnameseFormat4Ttf());

        Assert.Equal("SyntheticViSans", font.FamilyName);
        Assert.Equal(1000, font.UnitsPerEm);
        Assert.True(font.HasGlyph('A'));
        Assert.True(font.HasGlyph('\u0110')); // Đ
        Assert.True(font.HasGlyph('\u1EBF')); // ế
        Assert.True(font.HasGlyph('\u1EC7')); // ệ

        // NFD (decomposed combining marks) vs NFC (precomposed) MUST measure & render identically!
        string nfc = "Ti\u1EBFng Vi\u1EC7t \u2014 H\u00F3a \u0111\u01A1n GTGT";
        string nfd = nfc.Normalize(NormalizationForm.FormD);
        Assert.NotEqual(nfc, nfd);

        Assert.Equal(font.MeasureTextWidth(nfc, 12), font.MeasureTextWidth(nfd, 12), precision: 6);

        byte[] pdfNfc = PdfDocument.Create(pdf =>
        {
            pdf.AddPage().DrawText(nfc, 40, 60, 12, font);
        }).ToBytes();

        byte[] pdfNfd = PdfDocument.Create(pdf =>
        {
            pdf.AddPage().DrawText(nfd, 40, 60, 12, font);
        }).ToBytes();

        Assert.Equal(pdfNfc, pdfNfd);

        // Multi-page sharing: font must be embedded ONLY ONCE across both pages!
        byte[] twoPagePdf = PdfDocument.Create(pdf =>
        {
            pdf.AddPage().DrawText("Trang 1: H\u00F3a \u0111\u01A1n GTGT", 40, 60, 12, font);
            pdf.AddPage().DrawText("Trang 2: Ti\u1EBFng Vi\u1EC7t \u2014 \u0110\u00E3 duy\u1EC7t", 40, 60, 12, font);
        }).ToBytes();

        string latin1 = Encoding.Latin1.GetString(twoPagePdf);
        Assert.Single(Regex.Matches(latin1, @"/Subtype /Type0"));
        Assert.Single(Regex.Matches(latin1, @"/Subtype /CIDFontType2"));
        AssertValidXrefTable(twoPagePdf);
    }

    [Fact]
    public void SystemTrueTypeFont_NormalizesVietnameseNfdToNfc_DeduplicatesAcrossPages_AndProducesExactXref()
    {
        string? latinFontPath = FindSystemLatinUnicodeFont();
        if (latinFontPath is null)
        {
            // Minimal Linux/Docker CI runners may ship without pre-installed Vietnamese TrueType fonts.
            return;
        }

        PdfFont font = PdfFont.FromFile(latinFontPath);
        Assert.True(font.UnitsPerEm > 0);
        Assert.True(font.GlyphCount > 100);
        Assert.True(font.HasGlyph('A'));
        Assert.True(font.HasGlyph('\u0110')); // Đ
        Assert.True(font.HasGlyph('\u1EC7')); // ệ

        string nfc = "Ti\u1EBFng Vi\u1EC7t \u2014 H\u00F3a \u0111\u01A1n GTGT";
        string nfd = nfc.Normalize(NormalizationForm.FormD);
        Assert.Equal(font.MeasureTextWidth(nfc, 12), font.MeasureTextWidth(nfd, 12), precision: 6);

        byte[] twoPagePdf = PdfDocument.Create(pdf =>
        {
            pdf.AddPage().DrawText(nfc, 40, 60, 12, font);
            pdf.AddPage().DrawText(nfd, 40, 60, 12, font);
        }).ToBytes();

        string latin1 = Encoding.Latin1.GetString(twoPagePdf);
        Assert.Single(Regex.Matches(latin1, @"/Subtype /Type0"));
        Assert.Single(Regex.Matches(latin1, @"/Subtype /CIDFontType2"));
        AssertValidXrefTable(twoPagePdf);
    }

    [Fact]
    public void TrueTypeCollectionTtc_ExtractsStandaloneTtfAndMapsTraditionalChineseGlyphs()
    {
        string? cjkTtcPath = FindWindowsTraditionalChineseTtc();
        if (cjkTtcPath is null)
        {
            // Non-Windows CI (Ubuntu without Windows msjh.ttc) skips Windows-specific .ttc file cleanly.
            return;
        }

        IReadOnlyList<PdfFont> faces = PdfFont.LoadCollection(cjkTtcPath);
        Assert.True(faces.Count >= 2, "Expected msjh.ttc to contain at least 2 font faces.");

        PdfFont msjh = faces[0];
        Assert.False(string.IsNullOrWhiteSpace(msjh.FamilyName));
        Assert.True(msjh.GlyphCount > 10_000);

        // Traditional Chinese enterprise characters must all resolve to real glyphs (non-zero GID).
        foreach (char cjk in "請假單應付金額發票明細表")
        {
            Assert.True(msjh.HasGlyph(cjk), $"Expected '{cjk}' to exist in {msjh.FullName}.");
        }

        // Extracted standalone /FontFile2 payload must be a valid standalone SFNT .ttf (0x00010000), NEVER 'ttcf'!
        byte[] standaloneTtf = msjh.Data.GetStandaloneTtfBytes();
        uint sfntSig = BinaryPrimitives.ReadUInt32BigEndian(standaloneTtf.AsSpan(0, 4));
        Assert.Equal(0x00010000u, sfntSig);

        // Standalone .ttf must re-parse cleanly, drop invalidated DSIG, and preserve identical cmap/hmtx behavior.
        PdfFont reparsed = PdfFont.FromBytes(standaloneTtf);
        Assert.False(reparsed.Data.Tables.ContainsKey("DSIG"));
        Assert.Equal(msjh.PostScriptName, reparsed.PostScriptName);
        Assert.Equal(msjh.GetGlyphId('發'), reparsed.GetGlyphId('發'));
        Assert.Equal(msjh.MeasureTextWidth("應付金額明細表", 11), reparsed.MeasureTextWidth("應付金額明細表", 11), precision: 6);
    }

    [Fact]
    public void AuditEdgeCases_NameId17Subfamily_SharedSpaceGidPreference_And_AllMissingGlyphs()
    {
        // 1. Typographic Family (NameID 16) + Typographic Subfamily (NameID 17) pairing (e.g. Calibri Light)
        const string calibriLightPath = @"C:\Windows\Fonts\calibril.ttf";
        if (File.Exists(calibriLightPath))
        {
            PdfFont calibriLight = PdfFont.FromFile(calibriLightPath);
            Assert.Equal("Calibri", calibriLight.FamilyName);
            Assert.Equal("Light", calibriLight.SubfamilyName);
        }

        // 2. When U+00A0 (NBSP) and U+0020 (Space) share a GID, /ToUnicode prefers ASCII space U+0020
        string? latinPath = FindSystemLatinUnicodeFont();
        if (latinPath is not null)
        {
            PdfFont font = PdfFont.FromFile(latinPath);
            ushort spaceGid = font.GetGlyphId(0x0020);
            ushort nbspGid = font.GetGlyphId(0x00A0);
            if (spaceGid != 0 && spaceGid == nbspGid)
            {
                byte[] pdfBytes = PdfDocument.Create(pdf =>
                {
                    pdf.CompressStreams = false;
                    PdfPageCanvas p = pdf.AddPage();
                    p.DrawText("A\u00A0B C", 40, 60, 12, font);
                }).ToBytes();

                string raw = Encoding.Latin1.GetString(pdfBytes);
                string expectedMapping = string.Create(CultureInfo.InvariantCulture, $"<{spaceGid:X4}> <0020>");
                Assert.Contains(expectedMapping, raw, StringComparison.Ordinal);
            }
        }

        // 3. String with 100% missing glyphs emits valid PDF with zero crash and valid xref
        PdfFont synthetic = PdfFont.FromBytes(BuildMinimalFormat12Ttf());
        byte[] missingOnlyPdf = PdfDocument.Create(pdf =>
        {
            pdf.AddPage().DrawText("ZZZZ", 40, 60, 12, synthetic);
        }).ToBytes();
        AssertValidXrefTable(missingOnlyPdf);
    }

    [Fact]
    public void VisualCheck_GeneratesMultilingualVietnameseChineseEnglishPdfForInspection()
    {
        string? regularPath = FindSystemLatinUnicodeFont();
        if (regularPath is null)
        {
            return;
        }

        string? boldPath = FindSystemLatinUnicodeBoldFont() ?? regularPath;
        string? cjkTtcPath = FindWindowsTraditionalChineseTtc();

        PdfFont regular = PdfFont.FromFile(regularPath);
        PdfFont bold = PdfFont.FromFile(boldPath);
        PdfFont? cjk = cjkTtcPath is not null ? PdfFont.FromFile(cjkTtcPath, faceIndex: 0) : null;

        string repoRoot = FindRepoRoot();
        string outputPath = Path.Combine(repoRoot, "artifacts", "visual-check", "step2_2_unicode_multilingual.pdf");

        var doc = PdfDocument.Create(pdf =>
        {
            pdf.Metadata.Title = "SheetPdf Step 2.2 — Hóa đơn GTGT / 增值稅發票";
            pdf.Metadata.Author = "Quy Doan";
            pdf.Metadata.Subject = "TrueType (.ttf/.ttc) Unicode CIDFontType2 + ToUnicode CMap Verification";

            PdfPageCanvas p = pdf.AddPage(PaperSize.A4, PageOrientation.Portrait);
            double m = 36;
            double w = p.Width - (m * 2);

            // Header Banner
            p.FillRectangle(m, m, w, 58, PdfColor.Navy);
            p.DrawText("HÓA ĐƠN GIÁ TRỊ GIA TĂNG (VAT INVOICE)", m + 14, m + 25, 15, bold, PdfColor.White);
            if (cjk is not null)
            {
                p.DrawText("增值稅統一發票 — 雙語多國語言 Unicode 測試", m + 14, m + 46, 10.5, cjk, PdfColor.LightGray);
            }
            else
            {
                p.DrawText("TrueType CIDFontType2 + ToUnicode CMap Verification", m + 14, m + 46, 10, regular, PdfColor.LightGray);
            }

            // Section 1: Vietnamese full tone/diacritics & NFD normalization test
            double y = 122;
            p.DrawText("1. Kiểm tra Tiếng Việt có dấu đầy đủ (NFC & NFD chuẩn hóa tự động)", m, y, 11.5, bold, PdfColor.Navy);
            y += 20;
            p.DrawRectangle(m, y - 12, w, 86, PdfColor.FromHex("#F5F7FA"), PdfColor.LightGray, 0.75);

            p.DrawText("Cộng hòa Xã hội Chủ nghĩa Việt Nam — Độc lập - Tự do - Hạnh phúc", m + 10, y + 6, 10.5, bold, PdfColor.Black);

            // Deliberately supply NFD decomposed Vietnamese text to prove NFC normalization renders cleanly!
            string nfdVietnamese = "Khách hàng: Công ty TNHH Cơ Khí Chính Xác Phương Đông — Quận 7, TP. Hồ Chí Minh"
                .Normalize(NormalizationForm.FormD);
            p.DrawText(nfdVietnamese, m + 10, y + 26, 10, regular, PdfColor.DarkGray);

            p.DrawText("Số tiền bằng chữ: Một trăm linh tám triệu năm trăm nghìn đồng chẵn.", m + 10, y + 46, 10, regular, PdfColor.Black);
            p.DrawText("Đầy đủ thanh điệu: ă â đ ê ô ơ ư — á à ả ã ạ — ắ ằ ẳ ẵ ặ — ế ề ể ễ ệ — ớ ờ ở ỡ ợ — ứ ừ ử ữ ự", m + 10, y + 64, 9.5, regular, PdfColor.Blue);

            // Section 2: Vietnamese Invoice Table with exact hmtx alignment
            y += 106;
            p.DrawText("2. Bảng kê chi tiết (căn lề theo độ rộng thật từ bảng hmtx)", m, y, 11.5, bold, PdfColor.Navy);
            y += 12;

            double[] colW = [38, 245.28, 55, 85, 100];
            string[] headers = ["STT", "Tên hàng hóa, dịch vụ", "SL", "Đơn giá", "Thành tiền"];
            PdfTextAlignment[] aligns =
            [
                PdfTextAlignment.Center,
                PdfTextAlignment.Left,
                PdfTextAlignment.Right,
                PdfTextAlignment.Right,
                PdfTextAlignment.Right
            ];

            double rowH = 24;
            double x = m;
            for (int c = 0; c < colW.Length; c++)
            {
                p.DrawRectangle(x, y, colW[c], rowH, PdfColor.Navy, PdfColor.Navy, 0.5);
                p.DrawText(headers[c], x + 6, y + 15.5, colW[c] - 12, 9.5, aligns[c], bold, PdfColor.White);
                x += colW[c];
            }

            (string Stt, string Name, string Qty, string Price, string Amount)[] items =
            [
                ("1", "Trục thép CNC độ chính xác cao (mã ĐN-01)", "150", "450,000", "67,500,000"),
                ("2", "Cảm biến quang học công nghiệp IP67", "40", "725,000", "29,000,000"),
                ("3", "Chi phí kiểm định chất lượng & hiệu chuẩn", "1", "12,000,000", "12,000,000")
            ];

            for (int r = 0; r < items.Length; r++)
            {
                double ry = y + ((r + 1) * rowH);
                PdfColor fill = r % 2 == 1 ? PdfColor.FromHex("#F9FAFC") : PdfColor.White;
                string[] vals = [items[r].Stt, items[r].Name, items[r].Qty, items[r].Price, items[r].Amount];
                x = m;
                for (int c = 0; c < colW.Length; c++)
                {
                    p.DrawRectangle(x, ry, colW[c], rowH, fill, PdfColor.LightGray, 0.5);
                    p.DrawText(vals[c], x + 6, ry + 15.5, colW[c] - 12, 9.5, aligns[c], regular, PdfColor.Black);
                    x += colW[c];
                }
            }

            double totalY = y + ((items.Length + 1) * rowH);
            double spanW = colW[0] + colW[1] + colW[2] + colW[3];
            p.DrawRectangle(m, totalY, spanW, rowH + 2, PdfColor.FromHex("#E9EFF7"), PdfColor.Navy, 0.75);
            p.DrawText("TỔNG CỘNG TIỀN THANH TOÁN (VNĐ)", m + 6, totalY + 16.5, spanW - 12, 10, PdfTextAlignment.Right, bold, PdfColor.Navy);
            p.DrawRectangle(m + spanW, totalY, colW[4], rowH + 2, PdfColor.FromHex("#E9EFF7"), PdfColor.Navy, 0.75);
            p.DrawText("108,500,000", m + spanW + 6, totalY + 16.5, colW[4] - 12, 10, PdfTextAlignment.Right, bold, PdfColor.Navy);

            // Section 3: Traditional Chinese (.ttc extraction) + European diacritics
            double sec3Y = totalY + 48;
            p.DrawText("3. Kiểm tra chữ Trung Phồn thể (.ttc) & Ký tự Châu Âu", m, sec3Y, 11.5, bold, PdfColor.Navy);
            sec3Y += 20;
            p.DrawRectangle(m, sec3Y - 12, w, 72, PdfColor.FromHex("#FFFDF5"), PdfColor.LightGray, 0.75);

            if (cjk is not null)
            {
                p.DrawText("表單名稱：員工請假暨加班核准明細表（財務部專用）", m + 10, sec3Y + 8, 10.5, cjk, PdfColor.Black);
                p.DrawText("統一發票號碼：AB-12345678　應付總金額：新台幣 壹佰零捌萬伍仟元整", m + 10, sec3Y + 28, 10, cjk, PdfColor.DarkGray);
            }
            else
            {
                p.DrawText("(CJK .ttc sample skipped on Linux host without msjh.ttc)", m + 10, sec3Y + 16, 10, regular, PdfColor.Gray);
            }

            p.DrawText("European UTF-8: François Müller (München) — Łukasz Żółć — Total: € 4,250.50", m + 10, sec3Y + 48, 9.5, regular, PdfColor.Black);

            // Footer
            p.DrawLine(m, p.Height - 44, p.Width - m, p.Height - 44, PdfColor.LightGray, 0.5);
            p.DrawText($"SheetPdf Step 2.2 — Fonts: {regular.FullName}" + (cjk is not null ? $" + {cjk.FullName}" : string.Empty), m, p.Height - 30, 8, regular, PdfColor.Gray);
            p.DrawText("Trang 1 / 1", m, p.Height - 30, w, 8, PdfTextAlignment.Right, bold, PdfColor.Gray);
        });

        doc.Save(outputPath);

        Assert.True(File.Exists(outputPath));
        AssertValidXrefTable(File.ReadAllBytes(outputPath));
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

        int cursor = headerEnd + 1 + 20; // skip entry 0
        for (int objId = 1; objId < entryCount; objId++)
        {
            string entryLine = Encoding.ASCII.GetString(pdfBytes, cursor, 20);
            int objOffset = int.Parse(entryLine.AsSpan(0, 10), CultureInfo.InvariantCulture);
            string expectedPrefix = string.Create(CultureInfo.InvariantCulture, $"{objId} 0 obj\n");
            Assert.Equal(expectedPrefix, Encoding.ASCII.GetString(pdfBytes, objOffset, expectedPrefix.Length));
            cursor += 20;
        }
    }

    private static string? FindSystemLatinUnicodeFont()
    {
        string[] candidates =
        [
            @"C:\Windows\Fonts\arial.ttf",
            @"C:\Windows\Fonts\calibri.ttf",
            @"C:\Windows\Fonts\segoeui.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
            "/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf",
            "/usr/share/fonts/truetype/ubuntu/Ubuntu-R.ttf",
            "/System/Library/Fonts/Supplemental/Arial.ttf"
        ];

        string? direct = candidates.FirstOrDefault(File.Exists);
        if (direct is not null)
        {
            return direct;
        }

        const string linuxFontRoot = "/usr/share/fonts";
        if (Directory.Exists(linuxFontRoot))
        {
            foreach (string path in Directory.EnumerateFiles(linuxFontRoot, "*.ttf", SearchOption.AllDirectories))
            {
                try
                {
                    PdfFont probe = PdfFont.FromFile(path);
                    if (probe.HasGlyph('A') && probe.HasGlyph('\u0110') && probe.HasGlyph('\u1EC7'))
                    {
                        return path;
                    }
                }
                catch
                {
                    // Skip unreadable or non-Unicode system fonts during discovery.
                }
            }
        }

        return null;
    }

    private static string? FindSystemLatinUnicodeBoldFont()
    {
        string[] candidates =
        [
            @"C:\Windows\Fonts\arialbd.ttf",
            @"C:\Windows\Fonts\calibrib.ttf",
            @"C:\Windows\Fonts\segoeuib.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
            "/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf"
        ];

        return candidates.FirstOrDefault(File.Exists);
    }

    private static string? FindWindowsTraditionalChineseTtc()
    {
        string[] candidates =
        [
            @"C:\Windows\Fonts\msjh.ttc",
            @"C:\Windows\Fonts\mingliub.ttc"
        ];

        return candidates.FirstOrDefault(File.Exists);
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

    /// <summary>
    /// Constructs a minimal, binary-valid SFNT TrueType font containing head, hhea, maxp, hmtx, cmap (Format 12), and name.
    /// </summary>
    private static byte[] BuildMinimalFormat12Ttf()
    {
        // head (54 bytes)
        byte[] head = new byte[54];
        BinaryPrimitives.WriteUInt32BigEndian(head.AsSpan(0, 4), 0x00010000);
        BinaryPrimitives.WriteUInt32BigEndian(head.AsSpan(12, 4), 0x5F0F3CF5); // magic
        BinaryPrimitives.WriteUInt16BigEndian(head.AsSpan(18, 2), 1000);       // unitsPerEm
        BinaryPrimitives.WriteInt16BigEndian(head.AsSpan(36, 2), 0);           // xMin
        BinaryPrimitives.WriteInt16BigEndian(head.AsSpan(38, 2), -200);        // yMin
        BinaryPrimitives.WriteInt16BigEndian(head.AsSpan(40, 2), 1000);        // xMax
        BinaryPrimitives.WriteInt16BigEndian(head.AsSpan(42, 2), 800);         // yMax

        // hhea (36 bytes)
        byte[] hhea = new byte[36];
        BinaryPrimitives.WriteUInt32BigEndian(hhea.AsSpan(0, 4), 0x00010000);
        BinaryPrimitives.WriteInt16BigEndian(hhea.AsSpan(4, 2), 800);  // ascent
        BinaryPrimitives.WriteInt16BigEndian(hhea.AsSpan(6, 2), -200); // descent
        BinaryPrimitives.WriteInt16BigEndian(hhea.AsSpan(8, 2), 0);    // lineGap
        BinaryPrimitives.WriteUInt16BigEndian(hhea.AsSpan(34, 2), 5);  // numberOfHMetrics

        // maxp (6 bytes)
        byte[] maxp = new byte[6];
        BinaryPrimitives.WriteUInt32BigEndian(maxp.AsSpan(0, 4), 0x00005000);
        BinaryPrimitives.WriteUInt16BigEndian(maxp.AsSpan(4, 2), 5); // numGlyphs: 0..4

        // hmtx (5 x 4 = 20 bytes)
        byte[] hmtx = new byte[20];
        ushort[] widths = [500, 600, 550, 1000, 1000];
        for (int i = 0; i < widths.Length; i++)
        {
            BinaryPrimitives.WriteUInt16BigEndian(hmtx.AsSpan(i * 4, 2), widths[i]);
        }

        // cmap with 1 Format 12 subtable (platform=3, encoding=10)
        // Groups: 'A'(0x41)->1, 'ệ'(0x1EC7)->2, '發'(0x767C)->3, U+20000->4
        byte[] cmap = new byte[4 + 8 + 16 + (4 * 12)];
        BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(0, 2), 0); // version
        BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(2, 2), 1); // numSubtables
        BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(4, 2), 3); // platform Windows
        BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(6, 2), 10); // UCS-4
        BinaryPrimitives.WriteUInt32BigEndian(cmap.AsSpan(8, 4), 12); // subtable offset

        int sub = 12;
        BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(sub, 2), 12); // format 12
        BinaryPrimitives.WriteUInt32BigEndian(cmap.AsSpan(sub + 4, 4), (uint)(16 + (4 * 12)));
        BinaryPrimitives.WriteUInt32BigEndian(cmap.AsSpan(sub + 12, 4), 4); // numGroups
        (uint Cp, uint Gid)[] groups = [(0x41, 1), (0x1EC7, 2), (0x767C, 3), (0x20000, 4)];
        for (int i = 0; i < groups.Length; i++)
        {
            int gOff = sub + 16 + (i * 12);
            BinaryPrimitives.WriteUInt32BigEndian(cmap.AsSpan(gOff, 4), groups[i].Cp);
            BinaryPrimitives.WriteUInt32BigEndian(cmap.AsSpan(gOff + 4, 4), groups[i].Cp);
            BinaryPrimitives.WriteUInt32BigEndian(cmap.AsSpan(gOff + 8, 4), groups[i].Gid);
        }

        // name table (NameID 1 = SyntheticSans, NameID 6 = SyntheticSans-Regular)
        byte[] famBytes = Encoding.BigEndianUnicode.GetBytes("SyntheticSans");
        byte[] psBytes = Encoding.BigEndianUnicode.GetBytes("SyntheticSans-Regular");
        int strOffset = 6 + (2 * 12);
        byte[] name = new byte[strOffset + famBytes.Length + psBytes.Length];
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(2, 2), 2);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(4, 2), (ushort)strOffset);
        // Record 0: Family
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(6, 2), 3);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(8, 2), 1);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(10, 2), 0x0409);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(12, 2), 1);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(14, 2), (ushort)famBytes.Length);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(16, 2), 0);
        // Record 1: PostScriptName
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(18, 2), 3);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(20, 2), 1);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(22, 2), 0x0409);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(24, 2), 6);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(26, 2), (ushort)psBytes.Length);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(28, 2), (ushort)famBytes.Length);

        famBytes.CopyTo(name.AsSpan(strOffset));
        psBytes.CopyTo(name.AsSpan(strOffset + famBytes.Length));

        return TrueTypeTableDirectory.AssembleTtf(
        [
            ("head", head),
            ("hhea", hhea),
            ("maxp", maxp),
            ("hmtx", hmtx),
            ("cmap", cmap),
            ("name", name)
        ]);
    }

    /// <summary>
    /// Constructs a minimal, binary-valid SFNT TrueType font using <c>cmap</c> Format 4 covering ASCII
    /// and Vietnamese precomposed characters so cross-platform CI runs without OS fonts.
    /// </summary>
    private static byte[] BuildMinimalVietnameseFormat4Ttf()
    {
        // Map ASCII 0x0020..0x007E (95 chars -> GIDs 1..95) plus discrete Vietnamese & punctuation segments.
        ushort[] extraChars =
        [
            0x00E3, // ã -> GID 96
            0x00F3, // ó -> GID 97
            0x0110, // Đ -> GID 98
            0x0111, // đ -> GID 99
            0x01A1, // ơ -> GID 100
            0x1EBF, // ế -> GID 101
            0x1EC7, // ệ -> GID 102
            0x2014  // — -> GID 103
        ];

        int numGlyphs = 1 + 95 + extraChars.Length; // 104 glyphs (0..103)

        byte[] head = new byte[54];
        BinaryPrimitives.WriteUInt32BigEndian(head.AsSpan(0, 4), 0x00010000);
        BinaryPrimitives.WriteUInt32BigEndian(head.AsSpan(12, 4), 0x5F0F3CF5);
        BinaryPrimitives.WriteUInt16BigEndian(head.AsSpan(18, 2), 1000);
        BinaryPrimitives.WriteInt16BigEndian(head.AsSpan(38, 2), -200);
        BinaryPrimitives.WriteInt16BigEndian(head.AsSpan(40, 2), 1000);
        BinaryPrimitives.WriteInt16BigEndian(head.AsSpan(42, 2), 800);

        byte[] hhea = new byte[36];
        BinaryPrimitives.WriteUInt32BigEndian(hhea.AsSpan(0, 4), 0x00010000);
        BinaryPrimitives.WriteInt16BigEndian(hhea.AsSpan(4, 2), 800);
        BinaryPrimitives.WriteInt16BigEndian(hhea.AsSpan(6, 2), -200);
        BinaryPrimitives.WriteUInt16BigEndian(hhea.AsSpan(34, 2), (ushort)numGlyphs);

        byte[] maxp = new byte[6];
        BinaryPrimitives.WriteUInt32BigEndian(maxp.AsSpan(0, 4), 0x00005000);
        BinaryPrimitives.WriteUInt16BigEndian(maxp.AsSpan(4, 2), (ushort)numGlyphs);

        byte[] hmtx = new byte[numGlyphs * 4];
        for (int g = 0; g < numGlyphs; g++)
        {
            ushort w = g == 1 ? (ushort)280 : (ushort)(520 + (g % 5) * 20);
            BinaryPrimitives.WriteUInt16BigEndian(hmtx.AsSpan(g * 4, 2), w);
        }

        // cmap Format 4: 1 ASCII range + extraChars.Length single-char segments + 1 sentinel (0xFFFF)
        int segCount = 1 + extraChars.Length + 1;
        int subtableLen = 16 + (segCount * 8);
        byte[] cmap = new byte[12 + subtableLen];
        BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(2, 2), 1);  // numSubtables
        BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(4, 2), 3);  // Windows
        BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(6, 2), 1);  // Unicode BMP
        BinaryPrimitives.WriteUInt32BigEndian(cmap.AsSpan(8, 4), 12); // subtable offset

        int sub = 12;
        BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(sub, 2), 4);
        BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(sub + 2, 2), (ushort)subtableLen);
        BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(sub + 6, 2), (ushort)(segCount * 2));

        ushort[] starts = new ushort[segCount];
        ushort[] ends = new ushort[segCount];
        short[] deltas = new short[segCount];

        starts[0] = 0x0020;
        ends[0] = 0x007E;
        deltas[0] = unchecked((short)(1 - 0x0020));

        for (int i = 0; i < extraChars.Length; i++)
        {
            starts[i + 1] = extraChars[i];
            ends[i + 1] = extraChars[i];
            int targetGid = 96 + i;
            deltas[i + 1] = unchecked((short)(targetGid - extraChars[i]));
        }

        starts[segCount - 1] = 0xFFFF;
        ends[segCount - 1] = 0xFFFF;
        deltas[segCount - 1] = 1;

        int offEnd = sub + 14;
        int offStart = offEnd + (segCount * 2) + 2; // +2 for reservedPad
        int offDelta = offStart + (segCount * 2);
        // idRangeOffset bytes remain 0 (all segments use direct idDelta mapping).

        for (int i = 0; i < segCount; i++)
        {
            BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(offEnd + (i * 2), 2), ends[i]);
            BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(offStart + (i * 2), 2), starts[i]);
            BinaryPrimitives.WriteInt16BigEndian(cmap.AsSpan(offDelta + (i * 2), 2), deltas[i]);
        }

        byte[] famBytes = Encoding.BigEndianUnicode.GetBytes("SyntheticViSans");
        byte[] psBytes = Encoding.BigEndianUnicode.GetBytes("SyntheticViSans-Regular");
        int strOffset = 6 + (2 * 12);
        byte[] name = new byte[strOffset + famBytes.Length + psBytes.Length];
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(2, 2), 2);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(4, 2), (ushort)strOffset);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(6, 2), 3);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(8, 2), 1);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(10, 2), 0x0409);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(12, 2), 1);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(14, 2), (ushort)famBytes.Length);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(18, 2), 3);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(20, 2), 1);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(22, 2), 0x0409);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(24, 2), 6);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(26, 2), (ushort)psBytes.Length);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(28, 2), (ushort)famBytes.Length);

        famBytes.CopyTo(name.AsSpan(strOffset));
        psBytes.CopyTo(name.AsSpan(strOffset + famBytes.Length));

        return TrueTypeTableDirectory.AssembleTtf(
        [
            ("head", head),
            ("hhea", hhea),
            ("maxp", maxp),
            ("hmtx", hmtx),
            ("cmap", cmap),
            ("name", name)
        ]);
    }
}
