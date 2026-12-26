using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using SheetPdf.Pdf.Fonts;

namespace SheetPdf.Tests;

public sealed class FontFallbackAndSubsettingTests
{
    [Fact]
    public void Subsetter_RecursivelyResolvesMultiLevelCompositeGlyphs_AndDropsUnusedGlyphs()
    {
        // Build a valid binary TrueType font with 206 glyphs:
        // GID 0=.notdef, GID 1='e', GID 5='^', GID 4='.', GID 2='ê'(comp: 1+5), GID 3='ệ'(comp: 2+4),
        // plus 200 heavy unused dummy glyphs (40,000 bytes).
        byte[] fullTtf = BuildCompositeGlyphTestTtf(unusedGlyphCount: 200);
        PdfFont font = PdfFont.FromBytes(fullTtf);

        Assert.Equal(206, font.GlyphCount);
        Assert.Equal((ushort)3, font.GetGlyphId('\u1EC7')); // ệ

        // Subsetting for ONLY GID 3 ('ệ') MUST transitively include 0, 1, 2, 3, 4, 5 (6 glyphs total)!
        TrueTypeSubsetResult subset = TrueTypeSubsetter.Subset(font.Data, [3]);
        Assert.Equal(6, subset.KeptGlyphCount);
        Assert.Matches(@"^[A-Z]{6}$", subset.SubsetTag);

        // Deterministic subset tag across repeated runs
        TrueTypeSubsetResult subset2 = TrueTypeSubsetter.Subset(font.Data, [3]);
        Assert.Equal(subset.SubsetTag, subset2.SubsetTag);
        Assert.Equal(subset.TtfBytes, subset2.TtfBytes);

        // Dramatic binary size reduction (from >41 KB down to ~1 KB)
        Assert.True(fullTtf.Length > 40_000);
        Assert.True(subset.TtfBytes.Length < 4_000, $"Expected compact subset < 4 KB, got {subset.TtfBytes.Length} bytes.");

        // Inspect subsetted loca table: GIDs 0..5 must have non-zero glyf slices; GIDs 6..205 must be 0-length.
        Dictionary<string, TrueTypeTableRecord> subsetTables = TrueTypeTableDirectory.ReadTables(subset.TtfBytes, 0);
        TrueTypeTableRecord headRec = subsetTables["head"];
        TrueTypeTableRecord locaRec = subsetTables["loca"];
        short indexToLocFormat = BinaryPrimitives.ReadInt16BigEndian(subset.TtfBytes.AsSpan(headRec.Offset + 50, 2));
        Assert.Equal((short)0, indexToLocFormat); // Fits in short loca format

        ReadOnlySpan<byte> locaSpan = subset.TtfBytes.AsSpan(locaRec.Offset, locaRec.Length);
        for (int gid = 0; gid < 206; gid++)
        {
            int start = BinaryPrimitives.ReadUInt16BigEndian(locaSpan.Slice(gid * 2, 2)) * 2;
            int end = BinaryPrimitives.ReadUInt16BigEndian(locaSpan.Slice((gid + 1) * 2, 2)) * 2;
            if (gid <= 5)
            {
                Assert.True(end > start, $"Expected kept composite/component GID {gid} to have non-empty glyf data.");
            }
            else
            {
                Assert.Equal(start, end);
            }
        }

        // Verify PdfDocument emits ISO 32000 XXXXXX+ subset tag when SubsetFonts=true, and omits it when false.
        byte[] subsetPdf = PdfDocument.Create(pdf =>
        {
            pdf.CompressStreams = false;
            pdf.SubsetFonts = true;
            pdf.AddPage().DrawText("\u1EC7", 40, 60, 12, font);
        }).ToBytes();

        string subsetRaw = Encoding.Latin1.GetString(subsetPdf);
        string expectedSubsetBaseFont = $"/{subset.SubsetTag}+CompositeSans-Regular";
        Assert.Contains($"/BaseFont {expectedSubsetBaseFont}", subsetRaw, StringComparison.Ordinal);
        Assert.Contains($"/FontName {expectedSubsetBaseFont}", subsetRaw, StringComparison.Ordinal);
        AssertValidXrefTable(subsetPdf);

        byte[] fullPdf = PdfDocument.Create(pdf =>
        {
            pdf.CompressStreams = false;
            pdf.SubsetFonts = false;
            pdf.AddPage().DrawText("\u1EC7", 40, 60, 12, font);
        }).ToBytes();

        string fullRaw = Encoding.Latin1.GetString(fullPdf);
        Assert.Contains("/BaseFont /CompositeSans-Regular", fullRaw, StringComparison.Ordinal);
        Assert.DoesNotContain(expectedSubsetBaseFont, fullRaw, StringComparison.Ordinal);
        Assert.True(subsetPdf.Length < fullPdf.Length / 5);
    }

    [Fact]
    public void Subsetter_HandlesCyclicCompositeGlyphsSafelyWithoutInfiniteLoop()
    {
        // Craft a minimal glyf buffer where GID 1 references GID 2 and GID 2 references GID 1.
        byte[] glyf = new byte[48];
        // GID 0 (0..12): simple glyph
        BinaryPrimitives.WriteInt16BigEndian(glyf.AsSpan(0, 2), 1);
        // GID 1 (12..28): composite referencing GID 2
        BinaryPrimitives.WriteInt16BigEndian(glyf.AsSpan(12, 2), -1);
        BinaryPrimitives.WriteUInt16BigEndian(glyf.AsSpan(22, 2), 0x0000); // flags: no MORE_COMPONENTS, 2-byte args
        BinaryPrimitives.WriteUInt16BigEndian(glyf.AsSpan(24, 2), 2);      // component GID 2
        // GID 2 (28..44): composite referencing GID 1
        BinaryPrimitives.WriteInt16BigEndian(glyf.AsSpan(28, 2), -1);
        BinaryPrimitives.WriteUInt16BigEndian(glyf.AsSpan(38, 2), 0x0000);
        BinaryPrimitives.WriteUInt16BigEndian(glyf.AsSpan(40, 2), 1);      // component GID 1

        int[] loca = [0, 12, 28, 44];
        HashSet<ushort> kept = TrueTypeSubsetter.ResolveCompositeClosure(glyf, loca, numGlyphs: 3, initialGlyphs: [1]);
        Assert.Equal([0, 1, 2], kept.Order().ToArray());
    }

    [Fact]
    public void FontRegistry_SegmentsMixedTextAcrossFallbackChain_AndEmitsSingleBtEtBlock()
    {
        PdfFont latinFont = PdfFont.FromBytes(BuildSingleScriptTestTtf("DemoLatin", "DemoLatin-Regular", [
            (' ', 300), ('I', 300), ('n', 500), ('v', 500), ('o', 500), ('i', 250), ('c', 500), ('e', 500),
            ('2', 550), ('0', 550), ('6', 550)
        ]));
        PdfFont cjkFont = PdfFont.FromBytes(BuildSingleScriptTestTtf("DemoCJK", "DemoCJK-Regular", [
            ('發', 1000), ('票', 1000)
        ]));

        var registry = new FontRegistry()
            .AddFont(latinFont)
            .AddFont(cjkFont)
            .SetFallbackOrder("DemoLatin", "DemoCJK");

        IReadOnlyList<PdfFont> chain = registry.ResolveChain("DemoLatin");
        Assert.Equal(2, chain.Count);
        Assert.Same(latinFont, chain[0]);
        Assert.Same(cjkFont, chain[1]);

        const string mixed = "Invoice 發票 2026";
        List<PdfTextRun> runs = FontRegistry.SegmentText(mixed, chain);
        Assert.Equal(3, runs.Count);
        Assert.Same(latinFont, runs[0].Font);
        Assert.Equal("Invoice ", runs[0].Text);
        Assert.Same(cjkFont, runs[1].Font);
        Assert.Equal("發票", runs[1].Text);
        Assert.Same(latinFont, runs[2].Font);
        Assert.Equal(" 2026", runs[2].Text);

        // Combined width matches exact sum of individual runs
        double expectedWidth = latinFont.MeasureTextWidth("Invoice ", 12)
            + cjkFont.MeasureTextWidth("發票", 12)
            + latinFont.MeasureTextWidth(" 2026", 12);
        Assert.Equal(expectedWidth, registry.MeasureTextWidth(mixed, 12, "DemoLatin"), precision: 6);

        // Single BT ... ET block seamlessly switches /TF1 -> /TF2 -> /TF1 on the same line
        byte[] pdfBytes = PdfDocument.Create(pdf =>
        {
            pdf.CompressStreams = false;
            pdf.AddPage().DrawText(mixed, 40, 60, 12, registry, "DemoLatin");
        }).ToBytes();

        string raw = Encoding.Latin1.GetString(pdfBytes);
        Assert.Equal(1, Regex.Count(raw, @"BT "));
        Assert.Contains("/TF1 12 Tf <", raw, StringComparison.Ordinal);
        Assert.Contains("/TF2 12 Tf <", raw, StringComparison.Ordinal);
        AssertValidXrefTable(pdfBytes);

        // AddDirectory gracefully skips OpenType CFF ('OTTO') files and loads valid .ttf files
        string tempDir = Path.Combine(Path.GetTempPath(), $"sheetpdf_fonts_{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);
        try
        {
            File.WriteAllBytes(Path.Combine(tempDir, "valid.ttf"), BuildSingleScriptTestTtf("FolderFont", "FolderFont-Regular", [('A', 600)]));
            byte[] fakeOtto = new byte[32];
            Encoding.ASCII.GetBytes("OTTO", fakeOtto.AsSpan(0, 4));
            File.WriteAllBytes(Path.Combine(tempDir, "ignored_cff.ttf"), fakeOtto);

            var dirRegistry = new FontRegistry().AddDirectory(tempDir);
            Assert.NotNull(dirRegistry.GetFont("FolderFont"));
        }
        finally
        {
            Directory.Delete(tempDir, recursive: true);
        }

        // Thread safety across concurrent fallback lookups & measurements
        Parallel.For(0, 32, _ =>
        {
            double w = registry.MeasureTextWidth(mixed, 12, "DemoLatin");
            Assert.Equal(expectedWidth, w, precision: 6);
        });

        // Audit edge case 1: Without SetFallbackOrder, other registered families still act as automatic fallback
        var implicitRegistry = new FontRegistry()
            .AddFont(latinFont)
            .AddFont(cjkFont);
        IReadOnlyList<PdfFont> implicitChain = implicitRegistry.ResolveChain("DemoLatin");
        Assert.Equal(2, implicitChain.Count);
        Assert.Same(latinFont, implicitChain[0]);
        Assert.Same(cjkFont, implicitChain[1]);

        // Audit edge case 2: Registering the same font bytes twice deduplicates the face cleanly
        byte[] latinBytes = BuildSingleScriptTestTtf("DemoLatin", "DemoLatin-Regular", [('A', 600)]);
        var dedupRegistry = new FontRegistry()
            .AddFont(latinBytes)
            .AddFont(latinBytes, familyAlias: "CorporateSans");
        Assert.Single(dedupRegistry.RegisteredFonts);
        Assert.Same(dedupRegistry.GetFont("DemoLatin"), dedupRegistry.GetFont("CorporateSans"));

        // Audit edge case 3: Empty fallback chain throws consistently even on empty text
        var doc = new PdfDocument();
        PdfPageCanvas page = doc.AddPage();
        Assert.Throws<ArgumentException>(() =>
            page.DrawText(string.Empty, 10, 10, 100, 12, PdfTextAlignment.Left, Array.Empty<PdfFont>()));
    }

    [Fact]
    public void VisualCheck_RealWindowsMultilingualFallbackAndSubsetting_ShrinksPdfBelow200Kb()
    {
        const string arialPath = @"C:\Windows\Fonts\arial.ttf";
        const string arialBoldPath = @"C:\Windows\Fonts\arialbd.ttf";
        const string msjhPath = @"C:\Windows\Fonts\msjh.ttc";

        if (!File.Exists(arialPath) || !File.Exists(arialBoldPath) || !File.Exists(msjhPath))
        {
            // Fontless Linux CI validates composite subsetting & fallback via the synthetic tests above.
            return;
        }

        var fonts = new FontRegistry()
            .AddFont(arialPath)
            .AddFont(arialBoldPath)
            .AddFont(msjhPath)
            .SetFallbackOrder("Arial", "Microsoft JhengHei");

        string repoRoot = FindRepoRoot();
        string outputPath = Path.Combine(repoRoot, "artifacts", "visual-check", "step2_3_fallback_subset.pdf");

        var doc = PdfDocument.Create(pdf =>
        {
            pdf.SubsetFonts = true;
            pdf.Metadata.Title = "SheetPdf Step 2.3 — Font Fallback & Subsetting (VI + 繁體中文 + EN)";
            pdf.Metadata.Author = "Quy Doan";

            PdfPageCanvas p = pdf.AddPage(PaperSize.A4, PageOrientation.Portrait);
            double m = 36;
            double w = p.Width - (m * 2);

            // Header Banner — SINGLE DrawText call mixing Vietnamese + Traditional Chinese + English!
            p.FillRectangle(m, m, w, 58, PdfColor.Navy);
            p.DrawText("HÓA ĐƠN GTGT / 增值稅發票 — VAT INVOICE", m + 14, m + 26, 14.5, fonts, "Arial", bold: true, color: PdfColor.White);
            p.DrawText("Tự động Fallback (Arial → Microsoft JhengHei) + Cắt gọt Font (glyf/loca Subsetting)", m + 14, m + 46, 9.5, fonts, "Arial", color: PdfColor.LightGray);

            // Mixed-script lines using single DrawText calls
            double y = 122;
            p.DrawText("1. Kiểm tra trộn lẫn Việt – Trung – Anh trên cùng một dòng (Single DrawText)", m, y, 11, fonts, "Arial", bold: true, color: PdfColor.Navy);
            y += 18;
            p.DrawRectangle(m, y - 10, w, 92, PdfColor.FromHex("#F5F7FA"), PdfColor.LightGray, 0.75);

            p.DrawText("Đơn vị / 公司名稱：Công ty TNHH Cơ Khí Phương Đông（東方精密機械有限公司）", m + 10, y + 8, 10, fonts, "Arial", color: PdfColor.Black);
            p.DrawText("Nhân sự / 申請人：Nguyễn Thị Thúy Kiều（阮氏翠翹）— Mã NV / 工號：VN-00842", m + 10, y + 28, 10, fonts, "Arial", color: PdfColor.DarkGray);
            p.DrawText("Ghi chú / 備註：Đơn nghỉ phép có lương（特休假）— Đã duyệt（已核准）", m + 10, y + 48, 10, fonts, "Arial", color: PdfColor.Black);
            p.DrawText("Thanh điệu ghép (Composite Glyphs): ế ề ể ễ ệ — ắ ằ ẳ ẵ ặ — ớ ờ ở ỡ ợ — ứ ừ ử ữ ự — ₫ €", m + 10, y + 68, 9.5, fonts, "Arial", color: PdfColor.Blue);

            // Bilingual Enterprise Table with mixed-script headers & cells
            y += 112;
            p.DrawText("2. Bảng kê song ngữ / 雙語明細表 (Căn lề chính xác từng pixel)", m, y, 11, fonts, "Arial", bold: true, color: PdfColor.Navy);
            y += 12;

            double[] colW = [38, 255.28, 50, 85, 95];
            string[] headers = ["STT", "Hạng mục / 項目說明", "SL", "Đơn giá", "Thành tiền"];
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
                p.DrawText(headers[c], x + 6, y + 15.5, colW[c] - 12, 9.2, aligns[c], fonts, "Arial", bold: true, color: PdfColor.White);
                x += colW[c];
            }

            (string No, string Desc, string Qty, string Price, string Amount)[] rows =
            [
                ("1", "Trục thép CNC / 精密數控車床主軸 (ĐN-01)", "150", "450,000", "67,500,000"),
                ("2", "Cảm biến quang / 光學工業感測器 IP67", "40", "725,000", "29,000,000"),
                ("3", "Hiệu chuẩn QA / 品質檢驗與校準費用", "1", "12,000,000", "12,000,000")
            ];

            for (int r = 0; r < rows.Length; r++)
            {
                double ry = y + ((r + 1) * rowH);
                PdfColor fill = r % 2 == 1 ? PdfColor.FromHex("#F9FAFC") : PdfColor.White;
                string[] vals = [rows[r].No, rows[r].Desc, rows[r].Qty, rows[r].Price, rows[r].Amount];
                x = m;
                for (int c = 0; c < colW.Length; c++)
                {
                    p.DrawRectangle(x, ry, colW[c], rowH, fill, PdfColor.LightGray, 0.5);
                    p.DrawText(vals[c], x + 6, ry + 15.5, colW[c] - 12, 9.2, aligns[c], fonts, "Arial", color: PdfColor.Black);
                    x += colW[c];
                }
            }

            double totalY = y + ((rows.Length + 1) * rowH);
            double spanW = colW[0] + colW[1] + colW[2] + colW[3];
            p.DrawRectangle(m, totalY, spanW, rowH + 2, PdfColor.FromHex("#E9EFF7"), PdfColor.Navy, 0.75);
            p.DrawText("TỔNG CỘNG / 應付總金額 (VNĐ)", m + 6, totalY + 16.5, spanW - 12, 9.5, PdfTextAlignment.Right, fonts, "Arial", bold: true, color: PdfColor.Navy);
            p.DrawRectangle(m + spanW, totalY, colW[4], rowH + 2, PdfColor.FromHex("#E9EFF7"), PdfColor.Navy, 0.75);
            p.DrawText("108,500,000", m + spanW + 6, totalY + 16.5, colW[4] - 12, 9.5, PdfTextAlignment.Right, fonts, "Arial", bold: true, color: PdfColor.Navy);

            // Footer
            p.DrawLine(m, p.Height - 44, p.Width - m, p.Height - 44, PdfColor.LightGray, 0.5);
            p.DrawText("SheetPdf Step 2.3 — Font Fallback + Subsetting (Compact < 200 KB)", m, p.Height - 30, 8, fonts, "Arial", color: PdfColor.Gray);
            p.DrawText("Trang / 頁次 1 / 1", m, p.Height - 30, w, 8, PdfTextAlignment.Right, fonts, "Arial", bold: true, color: PdfColor.Gray);
        });

        doc.Save(outputPath);

        byte[] savedBytes = File.ReadAllBytes(outputPath);
        AssertValidXrefTable(savedBytes);

        // Must be dramatically smaller than the ~15 MB unsubsetted multilingual PDF (target: < 200 KB!)
        Assert.True(
            savedBytes.Length < 200_000,
            $"Expected subsetted multilingual VI+CJK PDF to be under 200 KB, but was {savedBytes.Length:N0} bytes.");

        string latin1 = Encoding.Latin1.GetString(savedBytes);
        Assert.True(Regex.Count(latin1, @"/BaseFont /[A-Z]{6}\+") >= 2, "Expected ISO 32000 XXXXXX+ subset tags on embedded fonts.");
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
    /// Builds a valid binary TrueType font with real glyf + loca tables, including a 2-level composite glyph
    /// (GID 3 'ệ' -> GID 2 'ê' + GID 4; GID 2 'ê' -> GID 1 'e' + GID 5) and N heavy unused dummy glyphs.
    /// </summary>
    private static byte[] BuildCompositeGlyphTestTtf(int unusedGlyphCount)
    {
        int numGlyphs = 6 + unusedGlyphCount;

        // Build individual glyph byte payloads (4-byte aligned).
        byte[][] glyphs = new byte[numGlyphs][];

        // GID 0 (.notdef), GID 1 ('e'), GID 4 (dot), GID 5 (circumflex): simple glyphs (numberOfContours = 1)
        glyphs[0] = MakeSimpleGlyph(20, 0x10);
        glyphs[1] = MakeSimpleGlyph(24, 0x11);
        glyphs[4] = MakeSimpleGlyph(16, 0x14);
        glyphs[5] = MakeSimpleGlyph(16, 0x15);

        // GID 2 ('ê'): composite of GID 1 (words + scale) and GID 5 (bytes, last)
        // Header (10) + comp1 (flags=0x0029: WORDS|SCALE|MORE, gid=1, 4 arg bytes, 2 scale bytes = 10 bytes)
        // + comp2 (flags=0x0000: bytes, gid=5, 2 arg bytes = 6 bytes) = 26 -> pad to 28 bytes.
        byte[] g2 = new byte[28];
        BinaryPrimitives.WriteInt16BigEndian(g2.AsSpan(0, 2), -1); // composite
        BinaryPrimitives.WriteUInt16BigEndian(g2.AsSpan(10, 2), 0x0029); // ARG_1_AND_2_ARE_WORDS | WE_HAVE_A_SCALE | MORE_COMPONENTS
        BinaryPrimitives.WriteUInt16BigEndian(g2.AsSpan(12, 2), 1);      // component GID 1
        BinaryPrimitives.WriteUInt16BigEndian(g2.AsSpan(20, 2), 0x0000); // last component
        BinaryPrimitives.WriteUInt16BigEndian(g2.AsSpan(22, 2), 5);      // component GID 5
        glyphs[2] = g2;

        // GID 3 ('ệ'): level-2 composite of GID 2 (MORE_COMPONENTS) and GID 4
        byte[] g3 = new byte[24];
        BinaryPrimitives.WriteInt16BigEndian(g3.AsSpan(0, 2), -1);
        BinaryPrimitives.WriteUInt16BigEndian(g3.AsSpan(10, 2), 0x0020); // MORE_COMPONENTS
        BinaryPrimitives.WriteUInt16BigEndian(g3.AsSpan(12, 2), 2);      // component GID 2 ('ê')
        BinaryPrimitives.WriteUInt16BigEndian(g3.AsSpan(16, 2), 0x0000); // last component
        BinaryPrimitives.WriteUInt16BigEndian(g3.AsSpan(18, 2), 4);      // component GID 4 (dot)
        glyphs[3] = g3;

        // Heavy unused dummy glyphs (200 bytes each)
        for (int i = 6; i < numGlyphs; i++)
        {
            glyphs[i] = MakeSimpleGlyph(200, (byte)(i & 0xFF));
        }

        // Pack glyf + long loca (indexToLocFormat = 1)
        int totalGlyf = glyphs.Sum(static g => g.Length);
        byte[] glyf = new byte[totalGlyf];
        byte[] loca = new byte[(numGlyphs + 1) * 4];
        int cursor = 0;
        for (int i = 0; i < numGlyphs; i++)
        {
            BinaryPrimitives.WriteUInt32BigEndian(loca.AsSpan(i * 4, 4), (uint)cursor);
            glyphs[i].CopyTo(glyf.AsSpan(cursor));
            cursor += glyphs[i].Length;
        }

        BinaryPrimitives.WriteUInt32BigEndian(loca.AsSpan(numGlyphs * 4, 4), (uint)cursor);

        // head (54 bytes, indexToLocFormat = 1)
        byte[] head = new byte[54];
        BinaryPrimitives.WriteUInt32BigEndian(head.AsSpan(0, 4), 0x00010000);
        BinaryPrimitives.WriteUInt32BigEndian(head.AsSpan(12, 4), 0x5F0F3CF5);
        BinaryPrimitives.WriteUInt16BigEndian(head.AsSpan(18, 2), 1000);
        BinaryPrimitives.WriteInt16BigEndian(head.AsSpan(38, 2), -200);
        BinaryPrimitives.WriteInt16BigEndian(head.AsSpan(40, 2), 1000);
        BinaryPrimitives.WriteInt16BigEndian(head.AsSpan(42, 2), 800);
        BinaryPrimitives.WriteInt16BigEndian(head.AsSpan(50, 2), 1); // long loca

        // hhea (36 bytes)
        byte[] hhea = new byte[36];
        BinaryPrimitives.WriteUInt32BigEndian(hhea.AsSpan(0, 4), 0x00010000);
        BinaryPrimitives.WriteInt16BigEndian(hhea.AsSpan(4, 2), 800);
        BinaryPrimitives.WriteInt16BigEndian(hhea.AsSpan(6, 2), -200);
        BinaryPrimitives.WriteUInt16BigEndian(hhea.AsSpan(34, 2), (ushort)numGlyphs);

        // maxp (32 bytes v1.0)
        byte[] maxp = new byte[32];
        BinaryPrimitives.WriteUInt32BigEndian(maxp.AsSpan(0, 4), 0x00010000);
        BinaryPrimitives.WriteUInt16BigEndian(maxp.AsSpan(4, 2), (ushort)numGlyphs);

        // hmtx
        byte[] hmtx = new byte[numGlyphs * 4];
        for (int i = 0; i < numGlyphs; i++)
        {
            BinaryPrimitives.WriteUInt16BigEndian(hmtx.AsSpan(i * 4, 2), 550);
        }

        // cmap Format 12 mapping 'e'(0x65)->1, 'ê'(0xEA)->2, 'ệ'(0x1EC7)->3
        byte[] cmap = BuildFormat12Cmap([('e', 1), ('\u00EA', 2), ('\u1EC7', 3)]);
        byte[] name = BuildNameTable("CompositeSans", "CompositeSans-Regular");

        return TrueTypeTableDirectory.AssembleTtf(
        [
            ("head", head),
            ("hhea", hhea),
            ("maxp", maxp),
            ("hmtx", hmtx),
            ("loca", loca),
            ("glyf", glyf),
            ("cmap", cmap),
            ("name", name)
        ]);
    }

    private static byte[] BuildSingleScriptTestTtf(string family, string psName, (char Ch, ushort Width)[] entries)
    {
        int numGlyphs = entries.Length + 1;
        var sorted = entries.OrderBy(static e => e.Ch).ToArray();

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
        BinaryPrimitives.WriteUInt16BigEndian(hmtx.AsSpan(0, 2), 500);
        var cmapPairs = new (char Ch, ushort Gid)[sorted.Length];
        for (int i = 0; i < sorted.Length; i++)
        {
            ushort gid = (ushort)(i + 1);
            BinaryPrimitives.WriteUInt16BigEndian(hmtx.AsSpan(gid * 4, 2), sorted[i].Width);
            cmapPairs[i] = (sorted[i].Ch, gid);
        }

        return TrueTypeTableDirectory.AssembleTtf(
        [
            ("head", head),
            ("hhea", hhea),
            ("maxp", maxp),
            ("hmtx", hmtx),
            ("cmap", BuildFormat12Cmap(cmapPairs)),
            ("name", BuildNameTable(family, psName))
        ]);
    }

    private static byte[] MakeSimpleGlyph(int byteLength, byte fillByte)
    {
        byte[] g = new byte[byteLength];
        Array.Fill(g, fillByte);
        BinaryPrimitives.WriteInt16BigEndian(g.AsSpan(0, 2), 1); // simple glyph (1 contour)
        return g;
    }

    private static byte[] BuildFormat12Cmap((char Ch, ushort Gid)[] pairs)
    {
        var sorted = pairs.OrderBy(static p => p.Ch).ToArray();
        int subLen = 16 + (sorted.Length * 12);
        byte[] cmap = new byte[12 + subLen];
        BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(2, 2), 1);
        BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(4, 2), 3);
        BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(6, 2), 10);
        BinaryPrimitives.WriteUInt32BigEndian(cmap.AsSpan(8, 4), 12);
        BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(12, 2), 12);
        BinaryPrimitives.WriteUInt32BigEndian(cmap.AsSpan(16, 4), (uint)subLen);
        BinaryPrimitives.WriteUInt32BigEndian(cmap.AsSpan(24, 4), (uint)sorted.Length);

        for (int i = 0; i < sorted.Length; i++)
        {
            int off = 28 + (i * 12);
            BinaryPrimitives.WriteUInt32BigEndian(cmap.AsSpan(off, 4), sorted[i].Ch);
            BinaryPrimitives.WriteUInt32BigEndian(cmap.AsSpan(off + 4, 4), sorted[i].Ch);
            BinaryPrimitives.WriteUInt32BigEndian(cmap.AsSpan(off + 8, 4), sorted[i].Gid);
        }

        return cmap;
    }

    private static byte[] BuildNameTable(string family, string psName)
    {
        byte[] famBytes = Encoding.BigEndianUnicode.GetBytes(family);
        byte[] psBytes = Encoding.BigEndianUnicode.GetBytes(psName);
        int strOffset = 6 + (2 * 12);
        byte[] name = new byte[strOffset + famBytes.Length + psBytes.Length];
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(2, 2), 2);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(4, 2), (ushort)strOffset);

        // NameID 1 = Family
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(6, 2), 3);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(8, 2), 1);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(10, 2), 0x0409);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(12, 2), 1);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(14, 2), (ushort)famBytes.Length);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(16, 2), 0);

        // NameID 6 = PostScriptName
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(18, 2), 3);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(20, 2), 1);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(22, 2), 0x0409);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(24, 2), 6);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(26, 2), (ushort)psBytes.Length);
        BinaryPrimitives.WriteUInt16BigEndian(name.AsSpan(28, 2), (ushort)famBytes.Length);

        famBytes.CopyTo(name.AsSpan(strOffset));
        psBytes.CopyTo(name.AsSpan(strOffset + famBytes.Length));
        return name;
    }
}
