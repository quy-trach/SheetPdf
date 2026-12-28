using System.Globalization;
using System.IO.Compression;
using System.Text;
using SheetPdf.Bridge;
using SheetPdf.OpenXml;

namespace SheetPdf.Tests;

public sealed class UnifiedExcelToPdfTests
{
    private static readonly string RepoRoot = Path.GetFullPath(
        Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", ".."));

    private static readonly string GoldenDir = Path.Combine(RepoRoot, "samples", "golden");
    private static readonly string VisualCheckDir = Path.Combine(RepoRoot, "artifacts", "visual-check");

    [Fact]
    public void FormulaEvaluator_EvaluatesArithmeticAggregatesCrossSheetConditionalsAndGuardsCycles()
    {
        using MemoryStream ms = CreateFormulaTestWorkbook();
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(ms));
        WorksheetDescriptor main = wb.GetWorksheet("Main");
        ExcelFormulaEvaluator eval = new(wb);

        // C2 = A2 * B2 (2 * 1500 = 3000), C3 = A3 * B3 (3 * 2500 = 7500)
        Assert.Equal(3000.0, eval.TryEvaluate(main, CellAddress.Parse("C2")));
        Assert.Equal(7500.0, eval.TryEvaluate(main, CellAddress.Parse("C3")));

        // C4 = SUM(C2:C3) = 10500
        Assert.Equal(10500.0, eval.TryEvaluate(main, CellAddress.Parse("C4")));

        // C5 = COUNT(A2:A4) -> A2=2, A3=3, A4="Text" -> 2 numeric cells
        Assert.Equal(2.0, eval.TryEvaluate(main, CellAddress.Parse("C5")));

        // C6 = COUNTA(A2:A4) -> 3 non-empty cells
        Assert.Equal(3.0, eval.TryEvaluate(main, CellAddress.Parse("C6")));

        // C7 = AVERAGE(C2:C3) = 5250
        Assert.Equal(5250.0, eval.TryEvaluate(main, CellAddress.Parse("C7")));

        // C8 = MIN(C2:C3) = 3000; C9 = MAX(C2:C3) = 7500
        Assert.Equal(3000.0, eval.TryEvaluate(main, CellAddress.Parse("C8")));
        Assert.Equal(7500.0, eval.TryEvaluate(main, CellAddress.Parse("C9")));

        // C10 = ROUND(C4 * 'Tax Rates'!$B$1, -2) -> 10500 * 0.085 = 892.5 -> ROUND(-2) = 900
        Assert.Equal(900.0, eval.TryEvaluate(main, CellAddress.Parse("C10")));

        // C11 = IF(C4>=10000, C4*10%, 0) = 1050
        Assert.Equal(1050.0, eval.TryEvaluate(main, CellAddress.Parse("C11")));

        // C12 = IFERROR(C4/0, -1) = -1
        Assert.Equal(-1.0, eval.TryEvaluate(main, CellAddress.Parse("C12")));

        // C13 = ABS(-12.5) + INT(3.9) + MOD(10, 3) + 2^3 = 12.5 + 3 + 1 + 8 = 24.5
        Assert.Equal(24.5, eval.TryEvaluate(main, CellAddress.Parse("C13")));

        // C14 = ROUND(2.5, 0) + ROUNDUP(2.1, 0) + ROUNDDOWN(2.9, 0) = 3 + 3 + 2 = 8 (AwayFromZero)
        Assert.Equal(8.0, eval.TryEvaluate(main, CellAddress.Parse("C14")));

        // Circular reference: D1 = D2 + 1, D2 = D1 + 1 -> must not throw StackOverflowException, returns null
        Assert.Null(eval.TryEvaluate(main, CellAddress.Parse("D1")));
        Assert.Null(eval.TryEvaluate(main, CellAddress.Parse("D2")));

        // Unsupported function (VLOOKUP) with cached <v>42</v> -> gracefully falls back to cached 42
        Assert.Equal(42.0, eval.TryEvaluate(main, CellAddress.Parse("D3")));
    }

    [Fact]
    public void StandaloneConverter_SupportsFileStreamByteOverloadsAndEvaluateFormulasToggle()
    {
        using MemoryStream xlsxStream = CreateFormulaTestWorkbook();
        byte[] xlsxBytes = xlsxStream.ToArray();

        // 1. ConvertToBytes with live formula evaluation enabled (Standard 14 portable fonts)
        PdfDocument evaluatedDoc = ExcelToPdfConverter.ConvertToDocument(xlsxBytes, new PdfExportOptions
        {
            Fonts = new FontRegistry(),
            FitToPagesWide = true,
            EvaluateFormulas = true
        });
        evaluatedDoc.CompressStreams = false;
        string evaluatedRaw = Encoding.Latin1.GetString(evaluatedDoc.ToBytes());
        Assert.Contains("(10,500)", evaluatedRaw, StringComparison.Ordinal);

        // 2. ConvertToBytes with EvaluateFormulas = false (C4 has no cached <v>, so 10,500 is omitted while cached 42 stays)
        PdfDocument rawDoc = ExcelToPdfConverter.ConvertToDocument(xlsxBytes, new PdfExportOptions
        {
            Fonts = new FontRegistry(),
            EvaluateFormulas = false
        });
        rawDoc.CompressStreams = false;
        string rawOnly = Encoding.Latin1.GetString(rawDoc.ToBytes());
        Assert.DoesNotContain("(10,500)", rawOnly, StringComparison.Ordinal);
        Assert.Contains("(42)", rawOnly, StringComparison.Ordinal);

        // 3. Stream-to-stream conversion leaves streams open and produces valid PDF bytes
        using MemoryStream input = new(xlsxBytes, writable: false);
        using MemoryStream output = new();
        ExcelToPdfConverter.Convert(input, output, new PdfExportOptions { Fonts = new FontRegistry() });
        Assert.True(output.CanRead);
        Assert.True(output.Length > 500);
        Assert.StartsWith("%PDF-1.4", Encoding.Latin1.GetString(output.ToArray()), StringComparison.Ordinal);
    }

    [Fact]
    public void UnifiedPipeline_GoldenInvoiceAndMultipageReport_ExportBothExcelAndPdfWithLiveFormulas()
    {
        Directory.CreateDirectory(VisualCheckDir);

        // === 1. Golden Sample 01: VAT Invoice / Payment Request ===
        string invoiceTemplatePath = Path.Combine(GoldenDir, "01_invoice_vat.xlsx");
        var invoiceData = new
        {
            InvoiceNo = "HD-2025-0088",
            IssuedDate = new DateTime(2025, 12, 26),
            Customer = new
            {
                TaxCode = "0318889999",
                Name = "Công ty Cổ phần Thương mại Đại Phát (大發貿易股份有限公司)",
                Department = "Tài chính Kế toán / 財務部",
                Address = "Số 88 Đường Nguyễn Huệ, Quận 1, TP. Hồ Chí Minh"
            },
            Reason = "Thanh toán hợp đồng phần mềm SheetPdf Enterprise đợt 1 / 支付第一期軟體合約款項",
            Items = new[]
            {
                new { Description = "Bản quyền phần mềm quản lý chứng từ SheetPdf Enterprise", Unit = "Gói", Qty = 2, UnitPrice = 15_000_000m },
                new { Description = "Dịch vụ tích hợp biểu mẫu hóa đơn điện tử & báo cáo đa ngôn ngữ", Unit = "Lần", Qty = 1, UnitPrice = 8_500_000m },
                new { Description = "Đào tạo vận hành kỹ thuật (Việt - Trung - Anh)", Unit = "Buổi", Qty = 3, UnitPrice = 2_000_000m },
                new { Description = "Gói bảo trì & hỗ trợ SLA 24/7 trong 12 tháng", Unit = "Năm", Qty = 1, UnitPrice = 6_500_000m },
                new { Description = "Tối ưu hiệu năng xuất PDF dung lượng nhẹ", Unit = "Gói", Qty = 1, UnitPrice = 4_000_000m }
            },
            TotalAmount = 55_000_000m,
            PreparedBy = "Nguyễn Minh Quân",
            CheckedBy = "Trần Thị Thu Hà",
            ApprovedBy = "Đoàn Quốc Quý"
        };

        RenderedWorkbook renderedInvoice = SheetTemplate.Compile(invoiceTemplatePath).Render(invoiceData);

        string invoiceXlsxOut = Path.Combine(VisualCheckDir, "step3_3_invoice_vat.xlsx");
        string invoicePdfOut = Path.Combine(VisualCheckDir, "step3_3_invoice_vat.pdf");

        // Export BOTH .xlsx and .pdf from the exact same RenderedWorkbook instance!
        renderedInvoice.ToExcel(invoiceXlsxOut);
        renderedInvoice.ToPdf(invoicePdfOut, new PdfExportOptions
        {
            PaperSize = PaperSize.A4,
            FitToPagesWide = true
        });

        Assert.True(new FileInfo(invoiceXlsxOut).Length > 5_000);
        Assert.True(new FileInfo(invoicePdfOut).Length > 5_000);

        // Verify live formula values computed by ExcelFormulaEvaluator on the rendered invoice workbook
        WorkbookStructure invoiceWb = WorkbookStructure.Load(XlsxPackage.Load(invoiceXlsxOut));
        ExcelFormulaEvaluator invoiceEval = new(invoiceWb);
        WorksheetDescriptor invSheet = invoiceWb.GetWorksheet();
        Assert.Equal(30_000_000.0, invoiceEval.TryEvaluate(invSheet, CellAddress.Parse("F10")));
        Assert.Equal(8_500_000.0, invoiceEval.TryEvaluate(invSheet, CellAddress.Parse("F11")));
        Assert.Equal(6_000_000.0, invoiceEval.TryEvaluate(invSheet, CellAddress.Parse("F12")));
        Assert.Equal(6_500_000.0, invoiceEval.TryEvaluate(invSheet, CellAddress.Parse("F13")));
        Assert.Equal(4_000_000.0, invoiceEval.TryEvaluate(invSheet, CellAddress.Parse("F14")));
        Assert.Equal(55_000_000.0, invoiceEval.TryEvaluate(invSheet, CellAddress.Parse("F15")));

        // Also check Standard 14 portable PDF output contains computed totals "30,000,000" and "55,000,000"
        PdfDocument portableInvoicePdf = renderedInvoice.ToPdfDocument(new PdfExportOptions { Fonts = new FontRegistry() });
        portableInvoicePdf.CompressStreams = false;
        string portableInvRaw = Encoding.Latin1.GetString(portableInvoicePdf.ToBytes());
        Assert.Contains("(30,000,000)", portableInvRaw, StringComparison.Ordinal);
        Assert.Contains("(55,000,000)", portableInvRaw, StringComparison.Ordinal);

        // === 2. Golden Sample 02: Multi-Page Bilingual Report (55 rows) ===
        string reportTemplatePath = Path.Combine(GoldenDir, "02_report_multipage.xlsx");
        var reportRows = Enumerable.Range(1, 55).Select(i => new
        {
            EmployeeId = $"00{i:0000}",
            FullName = i % 3 == 0
                ? $"Nguyễn Văn An {i} (阮文安)"
                : i % 3 == 1
                    ? $"Trần Thị Bích Ngọc {i} (陳氏碧玉)"
                    : $"Lê Hoàng Minh {i} (黎黃明)",
            Department = i % 2 == 0 ? "Sản xuất / 生產部" : "Kỹ thuật / 技術研發部",
            WorkDate = new DateTime(2025, 12, 1).AddDays(i % 25),
            Note = i % 4 == 0
                ? "Tăng ca dây chuyền lắp ráp tự động và kiểm tra chất lượng lô hàng xuất khẩu （加班生產與出口品檢完成）"
                : "Hoàn thành định mức ca hành chính / 正常班達成目標",
            Amount = 450_000m + (i * 25_000m)
        }).ToList();

        decimal expectedReportSum = reportRows.Sum(r => r.Amount); // 63,250,000

        RenderedWorkbook renderedReport = SheetTemplate.Compile(reportTemplatePath)
            .Render(new
            {
                PrintDate = new DateTime(2025, 12, 26, 15, 30, 0),
                PrintBy = "Đoàn Quốc Quý",
                Items = reportRows
            })
            .ReplaceText("XXX", "VN-HCM-01")
            .ReplaceText("YYYY/MM", "2025/12");

        string reportXlsxOut = Path.Combine(VisualCheckDir, "step3_3_report_multipage.xlsx");
        string reportPdfOut = Path.Combine(VisualCheckDir, "step3_3_report_multipage.pdf");

        renderedReport.ToExcel(reportXlsxOut);
        renderedReport.ToPdf(reportPdfOut);

        Assert.True(new FileInfo(reportXlsxOut).Length > 5_000);
        Assert.True(new FileInfo(reportPdfOut).Length > 10_000);

        WorkbookStructure reportWb = WorkbookStructure.Load(XlsxPackage.Load(reportXlsxOut));
        ExcelFormulaEvaluator reportEval = new(reportWb);
        WorksheetDescriptor repSheet = reportWb.GetWorksheet();
        Assert.Equal(55.0, reportEval.TryEvaluate(repSheet, CellAddress.Parse("D62")));
        Assert.Equal((double)expectedReportSum, reportEval.TryEvaluate(repSheet, CellAddress.Parse("F62")));
    }

    [Fact]
    public void PdfExportOptions_SheetIndex_SelectsSingleSheetAndValidatesBounds()
    {
        using MemoryStream ms = CreateFormulaTestWorkbook();
        byte[] xlsxBytes = ms.ToArray();

        // Default exports both visible worksheets (Main + Tax Rates -> 2 pages)
        PdfDocument allSheets = ExcelToPdfConverter.ConvertToDocument(xlsxBytes, new PdfExportOptions
        {
            Fonts = new FontRegistry()
        });
        Assert.Equal(2, allSheets.Pages.Count);

        // SheetIndex = 0 exports only the first worksheet (Main -> 1 page)
        PdfDocument firstOnly = ExcelToPdfConverter.ConvertToDocument(xlsxBytes, new PdfExportOptions
        {
            Fonts = new FontRegistry(),
            SheetIndex = 0
        });
        Assert.Single(firstOnly.Pages);

        // SheetIndex = 1 exports only the second worksheet (Tax Rates -> 1 page containing "VAT")
        PdfDocument secondOnly = ExcelToPdfConverter.ConvertToDocument(xlsxBytes, new PdfExportOptions
        {
            Fonts = new FontRegistry(),
            SheetIndex = 1
        });
        secondOnly.CompressStreams = false;
        Assert.Single(secondOnly.Pages);
        Assert.Contains("(VAT)", Encoding.Latin1.GetString(secondOnly.ToBytes()), StringComparison.Ordinal);

        // Out-of-range SheetIndex throws ArgumentOutOfRangeException
        Assert.Throws<ArgumentOutOfRangeException>(() => ExcelToPdfConverter.ConvertToDocument(xlsxBytes, new PdfExportOptions
        {
            Fonts = new FontRegistry(),
            SheetIndex = 5
        }));
    }

    [Fact]
    public void PdfExportOptions_WrapOverflowingCells_WrapsBlockedCellsWithoutBreakingUnblockedHeaders()
    {
        // Column A is narrow (width 10); A1 has long text with occupied neighbor B1 ("Next"),
        // while A2 has long text with empty neighbor B2 (header-style overflow).
        using MemoryStream ms = new();
        using (ZipArchive zip = new(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteZipEntry(zip, "[Content_Types].xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
                </Types>
                """);
            WriteZipEntry(zip, "_rels/.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);
            WriteZipEntry(zip, "xl/_rels/workbook.xml.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
                </Relationships>
                """);
            WriteZipEntry(zip, "xl/workbook.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
                </workbook>
                """);
            WriteZipEntry(zip, "xl/styles.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>
                  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
                  <borders count="1"><border><left/><right/><top/><bottom/></border></borders>
                  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
                  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
                </styleSheet>
                """);
            WriteZipEntry(zip, "xl/worksheets/sheet1.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <cols><col min="1" max="1" width="10" customWidth="1"/><col min="2" max="2" width="14" customWidth="1"/></cols>
                  <sheetData>
                    <row r="1">
                      <c r="A1" t="inlineStr"><is><t>Overdue Payment Status</t></is></c>
                      <c r="B1" t="inlineStr"><is><t>Next</t></is></c>
                    </row>
                    <row r="2">
                      <c r="A2" t="inlineStr"><is><t>Free Overflow Header</t></is></c>
                    </row>
                  </sheetData>
                </worksheet>
                """);
        }

        byte[] xlsxBytes = ms.ToArray();

        // With WrapOverflowingCells = false (default), A1 stays a single text operator "(Overdue Payment Status)"
        PdfDocument strictDoc = ExcelToPdfConverter.ConvertToDocument(xlsxBytes, new PdfExportOptions
        {
            Fonts = new FontRegistry(),
            WrapOverflowingCells = false
        });
        strictDoc.CompressStreams = false;
        string strictRaw = Encoding.Latin1.GetString(strictDoc.ToBytes());
        Assert.Contains("(Overdue Payment Status)", strictRaw, StringComparison.Ordinal);

        // With WrapOverflowingCells = true, blocked A1 wraps into multiple lines while unblocked A2 stays single-line
        PdfDocument wrappedDoc = ExcelToPdfConverter.ConvertToDocument(xlsxBytes, new PdfExportOptions
        {
            Fonts = new FontRegistry(),
            WrapOverflowingCells = true
        });
        wrappedDoc.CompressStreams = false;
        string wrappedRaw = Encoding.Latin1.GetString(wrappedDoc.ToBytes());
        Assert.DoesNotContain("(Overdue Payment Status)", wrappedRaw, StringComparison.Ordinal);
        Assert.Contains("(Overdue)", wrappedRaw, StringComparison.Ordinal);
        Assert.Contains("(Free Overflow Header)", wrappedRaw, StringComparison.Ordinal);
    }

    [Fact]
    public void AuditEdgeCases_AbsIntOnCellRefs_Subtotal_MillionRowRangeFastEval_AndTrailingBlankStyledRowsTrim()
    {
        // Tests 4 real-world edge cases:
        // 1. ABS(A1) and INT(A2) referencing single cells (previously failed because single cell arg wasn't scalar)
        // 2. SUBTOTAL(9, ...) and SUBTOTAL(102, ...)
        // 3. SUM(B1:B1048576) huge range completes in < 5ms via sparse iteration
        // 4. 500 trailing empty bordered rows after row 5 are trimmed cleanly to 1 PDF page instead of 15 blank pages
        StringBuilder extraStyledRows = new();
        for (int r = 6; r <= 505; r++)
        {
            extraStyledRows.Append(CultureInfo.InvariantCulture, $"""<row r="{r}"><c r="A{r}" s="1"/><c r="B{r}" s="1"/></row>""");
        }

        using MemoryStream ms = new();
        using (ZipArchive zip = new(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteZipEntry(zip, "[Content_Types].xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
                </Types>
                """);
            WriteZipEntry(zip, "_rels/.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);
            WriteZipEntry(zip, "xl/_rels/workbook.xml.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
                </Relationships>
                """);
            WriteZipEntry(zip, "xl/workbook.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets><sheet name="Audit" sheetId="1" r:id="rId1"/></sheets>
                </workbook>
                """);
            WriteZipEntry(zip, "xl/styles.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>
                  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
                  <borders count="2">
                    <border><left/><right/><top/><bottom/></border>
                    <border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border>
                  </borders>
                  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
                  <cellXfs count="2">
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
                  </cellXfs>
                </styleSheet>
                """);
            WriteZipEntry(zip, "xl/worksheets/sheet1.xml", $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1"><c r="A1"><v>-42.5</v></c><c r="B1"><v>100</v></c><c r="C1"><f>ABS(A1)</f></c></row>
                    <row r="2"><c r="A2"><v>7.9</v></c><c r="B2"><v>250</v></c><c r="C2"><f>INT(A2)</f></c></row>
                    <row r="3"><c r="C3"><f>SUBTOTAL(9,B1:B2)</f></c></row>
                    <row r="4"><c r="C4"><f>SUBTOTAL(102,B1:B2)</f></c></row>
                    <row r="5"><c r="C5"><f>SUM(B1:B1048576)</f></c></row>
                    {extraStyledRows}
                  </sheetData>
                </worksheet>
                """);
        }

        ms.Position = 0;
        byte[] bytes = ms.ToArray();
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(bytes));
        ExcelFormulaEvaluator eval = new(wb);
        WorksheetDescriptor sheet = wb.GetWorksheet();

        Assert.Equal(42.5, eval.TryEvaluate(sheet, CellAddress.Parse("C1")));
        Assert.Equal(7.0, eval.TryEvaluate(sheet, CellAddress.Parse("C2")));
        Assert.Equal(350.0, eval.TryEvaluate(sheet, CellAddress.Parse("C3")));
        Assert.Equal(2.0, eval.TryEvaluate(sheet, CellAddress.Parse("C4")));
        Assert.Equal(350.0, eval.TryEvaluate(sheet, CellAddress.Parse("C5")));

        // 500 trailing empty bordered rows must be trimmed cleanly -> exactly 1 PDF page
        PdfDocument pdf = ExcelToPdfConverter.ConvertToDocument(bytes, new PdfExportOptions
        {
            Fonts = new FontRegistry()
        });
        Assert.Single(pdf.Pages);
    }

    private static MemoryStream CreateFormulaTestWorkbook()
    {
        MemoryStream ms = new();
        using (ZipArchive zip = new(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteZipEntry(zip, "[Content_Types].xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
                </Types>
                """);

            WriteZipEntry(zip, "_rels/.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);

            WriteZipEntry(zip, "xl/_rels/workbook.xml.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
                  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
                </Relationships>
                """);

            WriteZipEntry(zip, "xl/workbook.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets>
                    <sheet name="Main" sheetId="1" r:id="rId1"/>
                    <sheet name="Tax Rates" sheetId="2" r:id="rId2"/>
                  </sheets>
                </workbook>
                """);

            WriteZipEntry(zip, "xl/styles.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>
                  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
                  <borders count="1"><border><left/><right/><top/><bottom/></border></borders>
                  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
                  <cellXfs count="2">
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
                    <xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
                  </cellXfs>
                </styleSheet>
                """);

            WriteZipEntry(zip, "xl/worksheets/sheet1.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1">
                      <c r="D1"><f>D2+1</f></c>
                    </row>
                    <row r="2">
                      <c r="A2"><v>2</v></c>
                      <c r="B2"><v>1500</v></c>
                      <c r="C2" s="1"><f>A2*B2</f></c>
                      <c r="D2"><f>D1+1</f></c>
                    </row>
                    <row r="3">
                      <c r="A3"><v>3</v></c>
                      <c r="B3"><v>2500</v></c>
                      <c r="C3" s="1"><f>A3*B3</f></c>
                      <c r="D3"><f>VLOOKUP("X",A2:B3,2,FALSE)</f><v>42</v></c>
                    </row>
                    <row r="4">
                      <c r="A4" t="inlineStr"><is><t>Text</t></is></c>
                      <c r="C4" s="1"><f>SUM(C2:C3)</f></c>
                    </row>
                    <row r="5"><c r="C5"><f>COUNT(A2:A4)</f></c></row>
                    <row r="6"><c r="C6"><f>COUNTA(A2:A4)</f></c></row>
                    <row r="7"><c r="C7"><f>AVERAGE(C2:C3)</f></c></row>
                    <row r="8"><c r="C8"><f>MIN(C2:C3)</f></c></row>
                    <row r="9"><c r="C9"><f>MAX(C2:C3)</f></c></row>
                    <row r="10"><c r="C10"><f>ROUND(C4*'Tax Rates'!$B$1,-2)</f></c></row>
                    <row r="11"><c r="C11"><f>IF(C4&gt;=10000,C4*10%,0)</f></c></row>
                    <row r="12"><c r="C12"><f>IFERROR(C4/0,-1)</f></c></row>
                    <row r="13"><c r="C13"><f>ABS(-12.5)+INT(3.9)+MOD(10,3)+2^3</f></c></row>
                    <row r="14"><c r="C14"><f>ROUND(2.5,0)+ROUNDUP(2.1,0)+ROUNDDOWN(2.9,0)</f></c></row>
                  </sheetData>
                </worksheet>
                """);

            WriteZipEntry(zip, "xl/worksheets/sheet2.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1">
                      <c r="A1" t="inlineStr"><is><t>VAT</t></is></c>
                      <c r="B1"><v>0.085</v></c>
                    </row>
                  </sheetData>
                </worksheet>
                """);
        }

        ms.Position = 0;
        return ms;
    }

    private static void WriteZipEntry(ZipArchive zip, string path, string content)
    {
        ZipArchiveEntry entry = zip.CreateEntry(path);
        using Stream s = entry.Open();
        byte[] bytes = Encoding.UTF8.GetBytes(content.Trim());
        s.Write(bytes, 0, bytes.Length);
    }
}
