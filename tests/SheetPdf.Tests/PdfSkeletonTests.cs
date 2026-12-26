using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using SheetPdf.Pdf;

namespace SheetPdf.Tests;

public sealed class PdfSkeletonTests
{
    [Fact]
    public void GeneratedPdf_HasValidHeaderBinaryMarkerExactXrefOffsetsAndTrailer()
    {
        var doc = PdfDocument.Create(pdf =>
        {
            pdf.Metadata.Title = "SheetPdf Skeleton Test";
            pdf.Metadata.Author = "Quy Doan";
            pdf.Metadata.CreationDate = new DateTimeOffset(2026, 12, 26, 9, 30, 0, TimeSpan.FromHours(7));

            PdfPageCanvas page = pdf.AddPage(PaperSize.A4, PageOrientation.Portrait);
            page.FillRectangle(36, 36, 523.28, 40, PdfColor.Navy);
            page.DrawText("SHEETPDF BINARY SKELETON", 48, 62, 16, PdfStandardFont.HelveticaBold, PdfColor.White);
            page.DrawLine(36, 90, 559.28, 90, PdfColor.Gray, 1.0, PdfLineStyle.Dashed);
            page.DrawText("Literal escapes: (parens) \\ backslash", 36, 112, 10, PdfStandardFont.Helvetica, PdfColor.DarkGray);
        });

        byte[] pdfBytes = doc.ToBytes();

        // 1. Header & ISO 32000 §7.5.2 binary marker
        Assert.Equal("%PDF-1.4\n", Encoding.ASCII.GetString(pdfBytes, 0, 9));
        Assert.Equal((byte)'%', pdfBytes[9]);
        Assert.True(pdfBytes[10] >= 128 && pdfBytes[11] >= 128 && pdfBytes[12] >= 128 && pdfBytes[13] >= 128);
        Assert.Equal((byte)'\n', pdfBytes[14]);

        // 2. Parse startxref & validate every single 20-byte xref entry against raw byte positions
        string latin1 = Encoding.Latin1.GetString(pdfBytes);
        Assert.EndsWith("%%EOF\n", latin1, StringComparison.Ordinal);

        Match startXrefMatch = Regex.Match(latin1, @"startxref\n(\d+)\n%%EOF\n$");
        Assert.True(startXrefMatch.Success, "Missing startxref footer.");

        int xrefOffset = int.Parse(startXrefMatch.Groups[1].Value, CultureInfo.InvariantCulture);
        Assert.Equal("xref\n", Encoding.ASCII.GetString(pdfBytes, xrefOffset, 5));

        int headerEnd = latin1.IndexOf('\n', xrefOffset + 5);
        string rangeHeader = latin1.Substring(xrefOffset + 5, headerEnd - (xrefOffset + 5));
        string[] rangeParts = rangeHeader.Split(' ');
        Assert.Equal("0", rangeParts[0]);
        int entryCount = int.Parse(rangeParts[1], CultureInfo.InvariantCulture);
        Assert.True(entryCount >= 6); // 0 free + Catalog + Pages + 2 Fonts + Content + Page + Info

        int cursor = headerEnd + 1;

        // Entry 0 must be exact 20 bytes free head
        string entry0 = Encoding.ASCII.GetString(pdfBytes, cursor, 20);
        Assert.Equal("0000000000 65535 f \n", entry0);
        cursor += 20;

        for (int objId = 1; objId < entryCount; objId++)
        {
            string entryLine = Encoding.ASCII.GetString(pdfBytes, cursor, 20);
            Assert.Matches(@"^\d{10} 00000 n \n$", entryLine);

            int objOffset = int.Parse(entryLine.AsSpan(0, 10), CultureInfo.InvariantCulture);
            string expectedPrefix = string.Create(CultureInfo.InvariantCulture, $"{objId} 0 obj\n");
            string actualPrefix = Encoding.ASCII.GetString(pdfBytes, objOffset, expectedPrefix.Length);
            Assert.Equal(expectedPrefix, actualPrefix);

            cursor += 20;
        }

        // Trailer directly follows the xref table
        string trailerSection = latin1.Substring(cursor);
        Assert.StartsWith("trailer\n", trailerSection, StringComparison.Ordinal);
        Assert.Contains($"/Size {entryCount}", trailerSection, StringComparison.Ordinal);
        Assert.Contains("/Root 1 0 R", trailerSection, StringComparison.Ordinal);
        Assert.Contains("/Info ", trailerSection, StringComparison.Ordinal);
        Assert.Contains("(D:20261226093000+07'00')", latin1, StringComparison.Ordinal);
    }

    [Fact]
    public void CompressedContentStream_DecompressesWithZLibAndMatchesExactOperators()
    {
        var doc = PdfDocument.Create(pdf =>
        {
            pdf.CompressStreams = true;
            PdfPageCanvas page = pdf.AddPage(PaperSize.A4, PageOrientation.Portrait);

            page.DrawRectangle(40, 50, 200, 30, PdfColor.FromHex("#D9E1F2"), PdfColor.Navy, 1.5, PdfLineStyle.Solid);
            page.DrawLine(40, 100, 240, 100, PdfColor.Red, 0.75, PdfLineStyle.Dotted);
            page.WithClip(40, 120, 120, 24, clipped =>
            {
                clipped.DrawText("Clipped (Text) \\ OK", 42, 136, 11, PdfStandardFont.CourierBold, PdfColor.Black);
            });
        });

        byte[] pdfBytes = doc.ToBytes();
        string decompressed = ExtractAndDecompressFirstStream(pdfBytes);

        // Page height = 841.89; rect top=50, h=30 -> pdfY = 841.89 - 50 - 30 = 761.89
        Assert.Contains("40 761.89 200 30 re B\n", decompressed, StringComparison.Ordinal);
        // Line y=100 -> pdfY = 741.89 with dotted pattern
        Assert.Contains("[1 2] 0 d\n", decompressed, StringComparison.Ordinal);
        Assert.Contains("40 741.89 m 240 741.89 l S\n", decompressed, StringComparison.Ordinal);
        // Clipped block: q / re W n / BT /F6 11 Tf ... Tj ET / Q
        Assert.Contains("q\n40 697.89 120 24 re W n\n", decompressed, StringComparison.Ordinal);
        Assert.Contains(@"BT /F6 11 Tf 42 705.89 Td (Clipped \(Text\) \\ OK) Tj ET", decompressed, StringComparison.Ordinal);
        Assert.Contains("\nQ\n", decompressed, StringComparison.Ordinal);
    }

    [Fact]
    public void ViVnCommaDecimalCulture_ProducesZeroCommasInPdfNumbers()
    {
        CultureInfo originalCulture = CultureInfo.CurrentCulture;
        CultureInfo originalUiCulture = CultureInfo.CurrentUICulture;

        try
        {
            var viVn = new CultureInfo("vi-VN");
            CultureInfo.CurrentCulture = viVn;
            CultureInfo.CurrentUICulture = viVn;

            var doc = PdfDocument.Create(pdf =>
            {
                pdf.CompressStreams = false;
                PdfPageCanvas page = pdf.AddPage(PaperSize.A4, PageOrientation.Portrait);
                page.DrawRectangle(36.25, 42.75, 250.5, 18.25, PdfColor.FromRgb(31, 78, 120), PdfColor.FromRgb(128, 64, 32), 0.75);
                page.DrawText("Locale Check 123.45", 40.5, 55.25, 10.5, PdfStandardFont.Helvetica, PdfColor.White);
            });

            string rawPdf = Encoding.Latin1.GetString(doc.ToBytes());
            Assert.Contains("/MediaBox [0 0 595.28 841.89]", rawPdf, StringComparison.Ordinal);
            Assert.DoesNotContain("595,28", rawPdf, StringComparison.Ordinal);
            Assert.DoesNotContain("841,89", rawPdf, StringComparison.Ordinal);
            Assert.DoesNotContain("36,25", rawPdf, StringComparison.Ordinal);
            Assert.DoesNotContain("0,75", rawPdf, StringComparison.Ordinal);
            Assert.Contains("0.1216 0.3059 0.4706 rg", rawPdf, StringComparison.Ordinal);
        }
        finally
        {
            CultureInfo.CurrentCulture = originalCulture;
            CultureInfo.CurrentUICulture = originalUiCulture;
        }
    }

    [Fact]
    public void NonSeekableOutputStream_WritesIdenticalBytesToMemoryBuffer()
    {
        var doc = PdfDocument.Create(pdf =>
        {
            PdfPageCanvas p1 = pdf.AddPage(PaperSize.Letter, PageOrientation.Portrait);
            p1.DrawText("Page 1", 72, 72, 12);

            PdfPageCanvas p2 = pdf.AddPage(PaperSize.Letter, PageOrientation.Landscape);
            p2.FillRectangle(36, 36, 100, 50, PdfColor.Blue);
        });

        byte[] expected = doc.ToBytes();

        using var backing = new MemoryStream();
        using var nonSeekable = new NonSeekableWriteStream(backing);
        doc.Save(nonSeekable);

        Assert.Equal(expected, backing.ToArray());
    }

    [Fact]
    public void UnicodeMetadata_EncodesUtf16BeHexWithBom()
    {
        var doc = PdfDocument.Create(pdf =>
        {
            pdf.Metadata.Title = "Hóa đơn GTGT — 發票";
            pdf.Metadata.Author = "Quy Doan";
            PdfPageCanvas page = pdf.AddPage();
            page.DrawText("Metadata Check", 40, 40, 12);
        });

        string rawPdf = Encoding.Latin1.GetString(doc.ToBytes());
        Assert.Contains("/Title <FEFF", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/Author (Quy Doan)", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void Guardrails_RejectEmptyDocUnbalancedStateAndInvalidInputs()
    {
        var emptyDoc = new PdfDocument();
        Assert.Throws<InvalidOperationException>(() => emptyDoc.ToBytes());

        var unbalancedDoc = PdfDocument.Create(pdf =>
        {
            PdfPageCanvas page = pdf.AddPage();
            Assert.Throws<InvalidOperationException>(() => page.RestoreState());
            page.SaveState();
        });
        Assert.Throws<InvalidOperationException>(() => unbalancedDoc.ToBytes());

        // WithClip must restore state even if callback throws
        var clipDoc = PdfDocument.Create(pdf =>
        {
            PdfPageCanvas page = pdf.AddPage();
            Assert.Throws<InvalidOperationException>(() =>
                page.WithClip(10, 10, 50, 50, _ => throw new InvalidOperationException("boom")));
            Assert.Equal(0, page.GraphicsStateDepth);
        });
        Assert.NotEmpty(clipDoc.ToBytes());

        // Color hex parsing & paper size conversions
        Assert.Equal(new PdfColor(0x1F, 0x4E, 0x78), PdfColor.FromHex("#1F4E78"));
        Assert.Equal(new PdfColor(0x1F, 0x4E, 0x78), PdfColor.FromHex("FF1F4E78"));
        Assert.Equal(new PdfColor(0xFF, 0xAA, 0x00), PdfColor.FromHex("#FA0"));
        Assert.False(PdfColor.TryParseHex("ZZZZZZ", out _));

        PdfSize a4FromMm = PdfSize.FromMillimeters(210, 297);
        Assert.InRange(a4FromMm.Width, 595.2, 595.35);
        Assert.InRange(a4FromMm.Height, 841.8, 841.95);
    }

    [Fact]
    public void AuditEdgeCases_BlankPage_ControlCharSanitization_Determinism_And_NoCorruptFileOnError()
    {
        // 1. Blank page with all metadata cleared omits /Info and stays valid
        var blankDoc = PdfDocument.Create(pdf =>
        {
            pdf.Metadata.Creator = null;
            pdf.Metadata.Producer = null;
            pdf.AddPage(PaperSize.A4, PageOrientation.Portrait);
        });

        byte[] firstBytes = blankDoc.ToBytes();
        byte[] secondBytes = blankDoc.ToBytes();
        Assert.Equal(firstBytes, secondBytes); // Byte-for-byte deterministic

        string blankLatin1 = Encoding.Latin1.GetString(firstBytes);
        Assert.DoesNotContain("/Info ", blankLatin1, StringComparison.Ordinal);
        Assert.Contains("/Resources << >>", blankLatin1, StringComparison.Ordinal);

        // 2. WinAnsi single-line text sanitizes CRLF/tabs/C0 control codes (no undefined glyph codes in PDF)
        var sanitizedDoc = PdfDocument.Create(pdf =>
        {
            pdf.CompressStreams = false;
            PdfPageCanvas p = pdf.AddPage();
            p.DrawText("Line1\r\nLine2\tEnd\0\u0007", 40, 40, 10, PdfStandardFont.Helvetica);
        });

        string rawSanitized = Encoding.Latin1.GetString(sanitizedDoc.ToBytes());
        Assert.Contains("(Line1 Line2 End) Tj", rawSanitized, StringComparison.Ordinal);

        // MeasureTextWidth stays aligned with CRLF/C0 sanitization and WinAnsi em-dash width
        Assert.Equal(
            PdfPageCanvas.MeasureTextWidth("A B", 10, PdfStandardFont.Courier),
            PdfPageCanvas.MeasureTextWidth("A\r\nB\0", 10, PdfStandardFont.Courier),
            precision: 6);
        Assert.Equal(10.0, PdfPageCanvas.MeasureTextWidth("\u2014", 10, PdfStandardFont.Helvetica), precision: 6);

        // 3. Save(filePath) validates before creating file on disk (never leaves 0-byte corrupted file)
        string failedPath = Path.Combine(Path.GetTempPath(), $"sheetpdf_should_not_exist_{Guid.NewGuid():N}.pdf");
        try
        {
            var invalidDoc = new PdfDocument();
            Assert.Throws<InvalidOperationException>(() => invalidDoc.Save(failedPath));
            Assert.False(File.Exists(failedPath));
        }
        finally
        {
            if (File.Exists(failedPath))
            {
                File.Delete(failedPath);
            }
        }
    }

    [Fact]
    public void VisualCheck_GeneratesTwoPageEnterpriseSkeletonPdfForBrowserInspection()
    {
        string repoRoot = FindRepoRoot();
        string outputPath = Path.Combine(repoRoot, "artifacts", "visual-check", "step2_1_skeleton_a4.pdf");

        var doc = PdfDocument.Create(pdf =>
        {
            pdf.Metadata.Title = "SheetPdf Step 2.1 — PDF Binary Skeleton Sample";
            pdf.Metadata.Author = "Quy Doan";
            pdf.Metadata.Subject = "ISO 32000-1 Vector Primitives, FlateDecode, and Standard-14 Typography";

            // --- Page 1: A4 Portrait — Invoice Wireframe ---
            PdfPageCanvas p1 = pdf.AddPage(PaperSize.A4, PageOrientation.Portrait);
            double margin = 36;
            double contentW = p1.Width - (margin * 2); // 523.28 pt

            // Header banner
            p1.FillRectangle(margin, margin, contentW, 54, PdfColor.Navy);
            p1.DrawText("SHEETPDF PURE C# ENGINE", margin + 14, margin + 25, 16, PdfStandardFont.HelveticaBold, PdfColor.White);
            p1.DrawText("Step 2.1 Binary Skeleton  |  %PDF-1.4  |  FlateDecode  |  Zero Dependencies", margin + 14, margin + 43, 9, PdfStandardFont.Helvetica, PdfColor.LightGray);
            p1.DrawText("A4 PORTRAIT", margin, margin + 25, contentW - 14, 10, PdfTextAlignment.Right, PdfStandardFont.CourierBold, PdfColor.White);

            // Metadata box with subtle fill & border
            double metaTop = 104;
            p1.DrawRectangle(margin, metaTop, contentW, 56, PdfColor.FromHex("#F5F7FA"), PdfColor.LightGray, 0.75);
            p1.DrawText("Document No:", margin + 12, metaTop + 20, 9.5, PdfStandardFont.HelveticaBold, PdfColor.DarkGray);
            p1.DrawText("INV-2026-0001", margin + 92, metaTop + 20, 9.5, PdfStandardFont.CourierBold, PdfColor.Black);
            p1.DrawText("Issue Date:", margin + 12, metaTop + 38, 9.5, PdfStandardFont.HelveticaBold, PdfColor.DarkGray);
            p1.DrawText("2026/12/26", margin + 92, metaTop + 38, 9.5, PdfStandardFont.Helvetica, PdfColor.Black);

            p1.DrawText("Customer:", margin + 280, metaTop + 20, 9.5, PdfStandardFont.HelveticaBold, PdfColor.DarkGray);
            p1.DrawText("Northwind Manufacturing Ltd.", margin + 340, metaTop + 20, 9.5, PdfStandardFont.Helvetica, PdfColor.Black);
            p1.DrawText("Currency:", margin + 280, metaTop + 38, 9.5, PdfStandardFont.HelveticaBold, PdfColor.DarkGray);
            p1.DrawText("USD (Invariant Culture)", margin + 340, metaTop + 38, 9.5, PdfStandardFont.Helvetica, PdfColor.Black);

            // Table header + rows
            double tableTop = 178;
            double[] colWidths = [40, 223.28, 60, 95, 105];
            string[] headers = ["#", "Description", "Qty", "Unit Price", "Amount"];
            PdfTextAlignment[] aligns =
            [
                PdfTextAlignment.Center,
                PdfTextAlignment.Left,
                PdfTextAlignment.Right,
                PdfTextAlignment.Right,
                PdfTextAlignment.Right
            ];

            double rowH = 24;
            double x = margin;
            for (int c = 0; c < colWidths.Length; c++)
            {
                p1.DrawRectangle(x, tableTop, colWidths[c], rowH, PdfColor.FromHex("#1F4E78"), PdfColor.FromHex("#1F4E78"), 0.5);
                p1.DrawText(headers[c], x + 6, tableTop + 15.5, colWidths[c] - 12, 9.5, aligns[c], PdfStandardFont.HelveticaBold, PdfColor.White);
                x += colWidths[c];
            }

            (string No, string Desc, string Qty, string Price, string Amount)[] rows =
            [
                ("1", "Precision CNC Aluminum Bracket (Type A)", "120", "45.50", "5,460.00"),
                ("2", "Industrial Servo Cable Harness 5m", "40", "112.00", "4,480.00"),
                ("3", "Optical Limit Sensor Module (IP67)", "85", "28.40", "2,414.00"),
                ("4", "Factory Calibration & QA Certification", "1", "1,250.00", "1,250.00")
            ];

            for (int r = 0; r < rows.Length; r++)
            {
                double y = tableTop + ((r + 1) * rowH);
                PdfColor? fill = r % 2 == 1 ? PdfColor.FromHex("#F9FAFC") : PdfColor.White;
                string[] vals = [rows[r].No, rows[r].Desc, rows[r].Qty, rows[r].Price, rows[r].Amount];

                x = margin;
                for (int c = 0; c < colWidths.Length; c++)
                {
                    p1.DrawRectangle(x, y, colWidths[c], rowH, fill, PdfColor.LightGray, 0.5);
                    p1.DrawText(vals[c], x + 6, y + 15.5, colWidths[c] - 12, 9.5, aligns[c], PdfStandardFont.Helvetica, PdfColor.Black);
                    x += colWidths[c];
                }
            }

            // Total row
            double totalY = tableTop + ((rows.Length + 1) * rowH);
            double labelSpan = colWidths[0] + colWidths[1] + colWidths[2] + colWidths[3];
            p1.DrawRectangle(margin, totalY, labelSpan, rowH + 2, PdfColor.FromHex("#E9EFF7"), PdfColor.Navy, 0.75);
            p1.DrawText("GRAND TOTAL (USD)", margin + 6, totalY + 16.5, labelSpan - 12, 10, PdfTextAlignment.Right, PdfStandardFont.HelveticaBold, PdfColor.Navy);
            p1.DrawRectangle(margin + labelSpan, totalY, colWidths[4], rowH + 2, PdfColor.FromHex("#E9EFF7"), PdfColor.Navy, 0.75);
            p1.DrawText("13,604.00", margin + labelSpan + 6, totalY + 16.5, colWidths[4] - 12, 10, PdfTextAlignment.Right, PdfStandardFont.HelveticaBold, PdfColor.Navy);

            // Vector line styles & clipping showcase
            double demoTop = totalY + 46;
            p1.DrawText("Vector Line Styles & Clipping Region Verification", margin, demoTop, 11, PdfStandardFont.HelveticaBold, PdfColor.Navy);

            p1.DrawLine(margin, demoTop + 16, margin + 220, demoTop + 16, PdfColor.Black, 1.0, PdfLineStyle.Solid);
            p1.DrawText("Solid (1.0 pt)", margin + 232, demoTop + 19, 8.5, PdfStandardFont.Helvetica, PdfColor.DarkGray);

            p1.DrawLine(margin, demoTop + 32, margin + 220, demoTop + 32, PdfColor.Blue, 1.0, PdfLineStyle.Dashed);
            p1.DrawText("Dashed [4 2]", margin + 232, demoTop + 35, 8.5, PdfStandardFont.Helvetica, PdfColor.DarkGray);

            p1.DrawLine(margin, demoTop + 48, margin + 220, demoTop + 48, PdfColor.Green, 1.0, PdfLineStyle.Dotted);
            p1.DrawText("Dotted [1 2]", margin + 232, demoTop + 51, 8.5, PdfStandardFont.Helvetica, PdfColor.DarkGray);

            p1.DrawLine(margin, demoTop + 64, margin + 220, demoTop + 64, PdfColor.Red, 1.0, PdfLineStyle.DashDot);
            p1.DrawText("DashDot [4 2 1 2]", margin + 232, demoTop + 67, 8.5, PdfStandardFont.Helvetica, PdfColor.DarkGray);

            // Clipping box: intentionally draw text wider than box so clipping is visibly proven
            double clipX = margin + 350;
            double clipY = demoTop + 12;
            p1.StrokeRectangle(clipX, clipY, 173.28, 54, PdfColor.Navy, 0.75, PdfLineStyle.Dashed);
            p1.WithClip(clipX + 2, clipY + 2, 169.28, 50, clipped =>
            {
                clipped.FillRectangle(clipX, clipY, 220, 18, PdfColor.FromHex("#FFF2CC"));
                clipped.DrawText("CLIPPED OVERFLOW DEMO: this long sentence must be cleanly cut at the dashed right edge!", clipX + 6, clipY + 34, 9, PdfStandardFont.HelveticaOblique, PdfColor.Red);
            });

            // Footer
            p1.DrawLine(margin, p1.Height - 44, p1.Width - margin, p1.Height - 44, PdfColor.LightGray, 0.5);
            p1.DrawText("Generated by SheetPdf (Pure C# .NET 10, 0 external NuGet packages)", margin, p1.Height - 30, 8, PdfStandardFont.Helvetica, PdfColor.Gray);
            p1.DrawText("Page 1 / 2", margin, p1.Height - 30, contentW, 8, PdfTextAlignment.Right, PdfStandardFont.HelveticaBold, PdfColor.Gray);

            // --- Page 2: A4 Landscape — Font & Color Matrix ---
            PdfPageCanvas p2 = pdf.AddPage(PaperSize.A4, PageOrientation.Landscape);
            double p2ContentW = p2.Width - (margin * 2);

            p2.FillRectangle(margin, margin, p2ContentW, 42, PdfColor.DarkGray);
            p2.DrawText("A4 LANDSCAPE VERIFICATION — STANDARD 14 FONTS & RGB SWATCHES", margin + 12, margin + 26, 13, PdfStandardFont.HelveticaBold, PdfColor.White);

            PdfStandardFont[] fonts =
            [
                PdfStandardFont.Helvetica,
                PdfStandardFont.HelveticaBold,
                PdfStandardFont.HelveticaOblique,
                PdfStandardFont.HelveticaBoldOblique,
                PdfStandardFont.Courier,
                PdfStandardFont.CourierBold,
                PdfStandardFont.TimesRoman,
                PdfStandardFont.TimesBold
            ];

            double fy = 108;
            foreach (PdfStandardFont f in fonts)
            {
                string sample = $"{f}: The quick brown fox jumps over 0123456789 (SheetPdf)";
                double measured = PdfPageCanvas.MeasureTextWidth(sample, 11, f);
                p2.DrawText(sample, margin, fy, 11, f, PdfColor.Black);
                p2.DrawLine(margin, fy + 3, margin + measured, fy + 3, PdfColor.Blue, 0.5, PdfLineStyle.Dotted);
                fy += 26;
            }

            // Color swatch bar
            PdfColor[] swatches =
            [
                PdfColor.Navy,
                PdfColor.Blue,
                PdfColor.Green,
                PdfColor.Red,
                PdfColor.DarkGray,
                PdfColor.Gray,
                PdfColor.LightGray,
                PdfColor.FromHex("#FFF2CC")
            ];

            double sx = margin;
            double sy = fy + 24;
            foreach (PdfColor swatch in swatches)
            {
                p2.DrawRectangle(sx, sy, 86, 44, swatch, PdfColor.DarkGray, 0.5);
                p2.DrawText(swatch.ToHex(), sx, sy + 58, 86, 8.5, PdfTextAlignment.Center, PdfStandardFont.Courier, PdfColor.DarkGray);
                sx += 96;
            }

            p2.DrawLine(margin, p2.Height - 44, p2.Width - margin, p2.Height - 44, PdfColor.LightGray, 0.5);
            p2.DrawText("SheetPdf Step 2.1 Visual Verification Sample", margin, p2.Height - 30, 8, PdfStandardFont.Helvetica, PdfColor.Gray);
            p2.DrawText("Page 2 / 2", margin, p2.Height - 30, p2ContentW, 8, PdfTextAlignment.Right, PdfStandardFont.HelveticaBold, PdfColor.Gray);
        });

        doc.Save(outputPath);

        Assert.True(File.Exists(outputPath));
        byte[] savedBytes = File.ReadAllBytes(outputPath);
        Assert.InRange(savedBytes.Length, 1000, 20000);
        Assert.Equal("%PDF-1.4\n", Encoding.ASCII.GetString(savedBytes, 0, 9));
    }

    private static string ExtractAndDecompressFirstStream(byte[] pdfBytes)
    {
        string latin1 = Encoding.Latin1.GetString(pdfBytes);
        Match lengthMatch = Regex.Match(latin1, @"/Filter /FlateDecode /Length (\d+) >>\nstream\n");
        Assert.True(lengthMatch.Success, "Expected compressed FlateDecode stream.");

        int length = int.Parse(lengthMatch.Groups[1].Value, CultureInfo.InvariantCulture);
        int streamStart = lengthMatch.Index + lengthMatch.Length;
        Assert.Equal("\nendstream", Encoding.ASCII.GetString(pdfBytes, streamStart + length, 10));

        using var input = new MemoryStream(pdfBytes, streamStart, length, writable: false);
        using var zlib = new ZLibStream(input, CompressionMode.Decompress);
        using var reader = new StreamReader(zlib, Encoding.ASCII);
        return reader.ReadToEnd();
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

        throw new DirectoryNotFoundException("Could not locate SheetPdf.sln from test output directory.");
    }

    private sealed class NonSeekableWriteStream(Stream inner) : Stream
    {
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override void Flush() => inner.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => inner.Write(buffer, offset, count);
    }
}
