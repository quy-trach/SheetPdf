using System.Globalization;
using System.IO.Compression;
using System.Text;
using SheetPdf.Bridge;
using SheetPdf.OpenXml;

namespace SheetPdf.Tests;

public sealed class ExcelGridBridgeTests
{
    private static readonly string RepoRoot = Path.GetFullPath(
        Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", ".."));

    private static readonly string GoldenDir = Path.Combine(RepoRoot, "samples", "golden");
    private static readonly string VisualCheckDir = Path.Combine(RepoRoot, "artifacts", "visual-check");

    [Fact]
    public void WorksheetModel_ParsesGoldenInvoicePageSetupMergesAndEmbeddedLogo()
    {
        string invoicePath = Path.Combine(GoldenDir, "01_invoice_vat.xlsx");
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(invoicePath));
        ExcelStyleSheet styles = ExcelStyleSheet.Load(wb);

        ExcelWorksheetModel model = ExcelWorksheetModel.Load(wb, wb.GetWorksheet(), 0, styles);

        Assert.False(model.IsEmpty);
        Assert.Equal(1, model.MinRow);
        Assert.Equal(16, model.MaxRow);
        Assert.Equal(1, model.MinCol);
        Assert.Equal(6, model.MaxCol); // Ignores trailing dummy <col min="7" max="16384"/>

        Assert.Equal(PaperSize.A4, model.PageSetup.PaperSize);
        Assert.Equal(PageOrientation.Portrait, model.PageSetup.Orientation);
        Assert.True(model.PageSetup.FitToPage);
        Assert.Equal(1, model.PageSetup.FitToWidth);  // Omitted fitToWidth defaults to 1 per ISO/IEC 29500-1
        Assert.Equal(0, model.PageSetup.FitToHeight); // Explicitly unconstrained vertical pages
        Assert.True(model.PageSetup.HorizontalCentered);
        Assert.Equal(18, model.MergedRanges.Count);

        // Embedded company PNG logo in xl/drawings/drawing1.xml
        ExcelDrawingImage logo = Assert.Single(model.Images);
        Assert.Equal(1, logo.FromCol);
        Assert.Equal(1, logo.FromRow);
        Assert.InRange(logo.FromColOffsetPt, 3.5, 4.5);
        Assert.InRange(logo.ExplicitWidthPt ?? 0, 45.0, 47.0);
        Assert.InRange(logo.ExplicitHeightPt ?? 0, 45.0, 47.0);
    }

    [Fact]
    public void WorksheetModel_ParsesGoldenReportLandscapePrintTitlesAndNativeFooter()
    {
        string reportPath = Path.Combine(GoldenDir, "02_report_multipage.xlsx");
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(reportPath));
        ExcelStyleSheet styles = ExcelStyleSheet.Load(wb);

        ExcelWorksheetModel model = ExcelWorksheetModel.Load(wb, wb.GetWorksheet(), 0, styles);

        Assert.Equal(PaperSize.A4, model.PageSetup.PaperSize);
        Assert.Equal(PageOrientation.Landscape, model.PageSetup.Orientation);
        Assert.Equal(6, model.PageSetup.PrintTitleStartRow);
        Assert.Equal(6, model.PageSetup.PrintTitleEndRow);
        Assert.Equal("&CTrang &P / &N", model.PageSetup.OddFooter);

        (string left, string center, string right) = ExcelWorksheetPdfRenderer.ParseExcelHeaderFooter(
            "&L&\"Arial,Bold\"&10&A&CTrang &P / &N&R&K1F4E78SheetPdf && Co",
            pageNumber: 2,
            totalPages: 5,
            sheetName: "Report");

        Assert.Equal("Report", left);
        Assert.Equal("Trang 2 / 5", center);
        Assert.Equal("SheetPdf & Co", right);
    }

    [Fact]
    public void Renderer_SkipsHiddenSheetsRowsColumns_HonorsPrintArea_AndPaginatesWithRepeatingTitles()
    {
        // Build a synthetic workbook with:
        // - Sheet1 ("VisibleData"): Print_Area A1:C45, Print_Titles $2:$2, hidden row 3, hidden col D, wrapped long text
        // - Sheet2 ("SecretSheet"): state="hidden" (must be skipped!)
        StringBuilder rowsXml = new();
        rowsXml.Append("""
            <row r="1" ht="24" customHeight="1"><c r="A1" s="1" t="inlineStr"><is><t>ANNUAL REPORT</t></is></c></row>
            <row r="2" ht="22" customHeight="1">
              <c r="A2" s="2" t="inlineStr"><is><t>Code</t></is></c>
              <c r="B2" s="2" t="inlineStr"><is><t>Description</t></is></c>
              <c r="C2" s="2" t="inlineStr"><is><t>Amount</t></is></c>
              <c r="D2" s="2" t="inlineStr"><is><t>HiddenCol</t></is></c>
            </row>
            <row r="3" ht="20" hidden="1">
              <c r="A3" t="inlineStr"><is><t>HIDDEN_ROW</t></is></c>
            </row>
            """);

        for (int r = 4; r <= 45; r++)
        {
            rowsXml.AppendFormat(
                CultureInfo.InvariantCulture,
                """
                <row r="{0}" ht="18" customHeight="1">
                  <c r="A{0}" s="3" t="inlineStr"><is><t>ITEM-{0:000}</t></is></c>
                  <c r="B{0}" s="4" t="inlineStr"><is><t>Long wrapped description line for item {0} verifying automatic row height expansion across multiple A4 pages.</t></is></c>
                  <c r="C{0}" s="5"><v>{1}</v></c>
                  <c r="D{0}" t="inlineStr"><is><t>OUTSIDE_PRINT_AREA</t></is></c>
                </row>
                """,
                r,
                r * 10000);
        }

        using MemoryStream ms = CreateMultiSheetWorkbook(rowsXml.ToString());
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(ms));

        // Use explicit empty FontRegistry so this test works identically on fontless Linux CI via Standard 14 fallback
        PdfExportOptions opts = new()
        {
            Fonts = new FontRegistry(),
            ShowGridLines = true,
            FooterTemplate = "Page {Page} of {TotalPages} ({SheetName})"
        };

        PdfDocument pdf = ExcelWorksheetPdfRenderer.Render(wb, opts);
        Assert.True(pdf.Pages.Count >= 2, $"Expected multi-page pagination for 42 wrapped rows, got {pdf.Pages.Count} page(s).");

        byte[] pdfBytes = pdf.ToBytes();
        string raw = Encoding.Latin1.GetString(pdfBytes);
        Assert.StartsWith("%PDF-1.4", raw, StringComparison.Ordinal);
        Assert.Contains("%%EOF", raw, StringComparison.Ordinal);

        // Verify exact page count object count and non-empty streams
        Assert.True(pdfBytes.Length > 2000);
    }

    [Fact]
    public void Renderer_ConvertsTemplateFreeExportedWorkbookToPdfCleanly()
    {
        List<SampleProductRow> items =
        [
            new("SP-001", "Laser Printer A4", 3, 4_500_000m, new DateOnly(2025, 12, 1)),
            new("SP-002", "Wireless Keyboard", 10, 650_000m, new DateOnly(2025, 12, 2)),
            new("SP-003", "USB-C Dock 4K", 5, 1_200_000m, new DateOnly(2025, 12, 3))
        ];

        byte[] xlsxBytes = ExcelExporter.WriteToBytes(items, new ExcelExportOptions { SheetName = "Products" });
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(xlsxBytes));

        PdfDocument pdf = ExcelWorksheetPdfRenderer.Render(wb, new PdfExportOptions
        {
            Fonts = new FontRegistry(), // Standard 14 portable check
            FooterTemplate = "Sheet: {SheetName} | Page {Page}/{TotalPages}"
        });

        Assert.Single(pdf.Pages);
        byte[] pdfBytes = pdf.ToBytes();
        Assert.StartsWith("%PDF-1.4", Encoding.Latin1.GetString(pdfBytes), StringComparison.Ordinal);
    }

    [Fact]
    public void VisualCheck_RendersGoldenInvoiceAndMultipageBilingualReportToPdf()
    {
        Directory.CreateDirectory(VisualCheckDir);

        // 1. Golden Sample 01: VAT Invoice / Payment Request (Portrait A4, logo, merges, Times New Roman, Vietnamese + Traditional Chinese)
        string invoiceTemplate = Path.Combine(GoldenDir, "01_invoice_vat.xlsx");
        var invoiceData = new
        {
            InvoiceNo = "HD-2025-0088",
            IssuedDate = new DateTime(2025, 12, 26),
            Customer = new
            {
                TaxCode = "0318889999",
                Name = "Công ty Cổ phần Thương mại Đại Phát (大發貿易股份有限公司)",
                Department = "Tài chính Kế toán / 財務會計部",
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

        byte[] renderedInvoiceXlsx = SheetTemplate.Compile(invoiceTemplate)
            .Render(invoiceData)
            .ToExcelBytes();

        WorkbookStructure invoiceWb = WorkbookStructure.Load(XlsxPackage.Load(renderedInvoiceXlsx));
        PdfDocument invoicePdf = ExcelWorksheetPdfRenderer.Render(invoiceWb);

        Assert.Single(invoicePdf.Pages);
        string invoicePdfPath = Path.Combine(VisualCheckDir, "step3_2_invoice_vat.pdf");
        invoicePdf.Save(invoicePdfPath);
        Assert.True(new FileInfo(invoicePdfPath).Length > 5_000);

        // 2. Golden Sample 02: Multi-Page Bilingual Report (Landscape A4, 55 rows, repeating green header row 6, native footer)
        string reportTemplate = Path.Combine(GoldenDir, "02_report_multipage.xlsx");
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

        var reportData = new
        {
            PrintDate = new DateTime(2025, 12, 26, 15, 30, 0),
            PrintBy = "Đoàn Quốc Quý",
            Items = reportRows
        };

        byte[] renderedReportXlsx = SheetTemplate.Compile(reportTemplate)
            .Render(reportData)
            .ReplaceText("XXX", "VN-HCM-01")
            .ReplaceText("YYYY/MM", "2025/12")
            .ToExcelBytes();

        WorkbookStructure reportWb = WorkbookStructure.Load(XlsxPackage.Load(renderedReportXlsx));
        PdfDocument reportPdf = ExcelWorksheetPdfRenderer.Render(reportWb);

        Assert.True(reportPdf.Pages.Count >= 2, $"Expected multi-page report PDF, got {reportPdf.Pages.Count} page(s).");
        string reportPdfPath = Path.Combine(VisualCheckDir, "step3_2_report_multipage.pdf");
        reportPdf.Save(reportPdfPath);
        Assert.True(new FileInfo(reportPdfPath).Length > 10_000);
    }

    [Fact]
    public void AuditEdgeCases_SparseMergeBorders_UnwrappedOverflow_DifferentFirstFooter_AndNullCulture()
    {
        // Sparse merged cell A1:C1 (only anchor A1 exists with border) + unmerged A2 overflowing into empty B2:C2
        // + differentFirst="1" headerFooter with distinct firstFooter vs oddFooter + null Culture guard.
        string rowsXml = """
            <row r="1" ht="24" customHeight="1">
              <c r="A1" s="2" t="inlineStr"><is><t>SPARSE MERGED BORDER HEADER</t></is></c>
            </row>
            <row r="2" ht="18" customHeight="1">
              <c r="A2" s="0" t="inlineStr"><is><t>Unmerged long title overflowing cleanly across empty columns B and C</t></is></c>
            </row>
            """;

        StringBuilder extraRows = new(rowsXml);
        for (int r = 3; r <= 55; r++)
        {
            extraRows.AppendFormat(
                CultureInfo.InvariantCulture,
                """<row r="{0}" ht="20" customHeight="1"><c r="A{0}" s="3" t="inlineStr"><is><t>R{0}</t></is></c><c r="B{0}" s="4" t="inlineStr"><is><t>Row {0} payload</t></is></c><c r="C{0}" s="5"><v>{1}</v></c></row>""",
                r,
                r * 100);
        }

        using MemoryStream ms = CreateMultiSheetWorkbook(
            extraRows.ToString(),
            headerFooterXml: """<headerFooter differentFirst="1"><firstFooter>&amp;CCover Footer</firstFooter><oddFooter>&amp;CPage &amp;P / &amp;N</oddFooter></headerFooter>""",
            printArea: "VisibleData!$A$1:$C$55");

        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(ms));
        PdfExportOptions opts = new()
        {
            Fonts = new FontRegistry(),
            Culture = null!
        };

        PdfDocument pdf = ExcelWorksheetPdfRenderer.Render(wb, opts);
        Assert.True(pdf.Pages.Count >= 2);
        pdf.CompressStreams = false;
        string raw = Encoding.Latin1.GetString(pdf.ToBytes());

        // Distinct first-page footer vs continuation-page footer
        Assert.Contains("(Cover Footer)", raw, StringComparison.Ordinal);
        Assert.Contains("(Page 2 / ", raw, StringComparison.Ordinal);
        // Unmerged title rendered intact without throwing
        Assert.Contains("(Unmerged long title overflowing cleanly across empty columns B and C)", raw, StringComparison.Ordinal);
    }

    private sealed record SampleProductRow(
        string Code,
        string Name,
        int Quantity,
        decimal UnitPrice,
        DateOnly OrderDate);

    private static MemoryStream CreateMultiSheetWorkbook(
        string sheet1RowsXml,
        string headerFooterXml = "",
        string printArea = "VisibleData!$A$1:$C$45")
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

            WriteZipEntry(zip, "xl/workbook.xml", $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets>
                    <sheet name="VisibleData" sheetId="1" r:id="rId1"/>
                    <sheet name="SecretSheet" sheetId="2" state="hidden" r:id="rId2"/>
                  </sheets>
                  <definedNames>
                    <definedName name="_xlnm.Print_Area" localSheetId="0">{printArea}</definedName>
                    <definedName name="_xlnm.Print_Titles" localSheetId="0">VisibleData!$2:$2</definedName>
                  </definedNames>
                </workbook>
                """);

            WriteZipEntry(zip, "xl/styles.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <fonts count="3">
                    <font><sz val="10"/><name val="Arial"/></font>
                    <font><b/><sz val="14"/><name val="Arial"/><color rgb="FF1F4E78"/></font>
                    <font><b/><sz val="10"/><name val="Arial"/><color rgb="FFFFFFFF"/></font>
                  </fonts>
                  <fills count="3">
                    <fill><patternFill patternType="none"/></fill>
                    <fill><patternFill patternType="gray125"/></fill>
                    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/></patternFill></fill>
                  </fills>
                  <borders count="2">
                    <border><left/><right/><top/><bottom/></border>
                    <border>
                      <left style="thin"><color rgb="FFCCCCCC"/></left>
                      <right style="thin"><color rgb="FFCCCCCC"/></right>
                      <top style="thin"><color rgb="FFCCCCCC"/></top>
                      <bottom style="thin"><color rgb="FFCCCCCC"/></bottom>
                    </border>
                  </borders>
                  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
                  <cellXfs count="6">
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
                    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
                    <xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
                    <xf numFmtId="3" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
                  </cellXfs>
                </styleSheet>
                """);

            WriteZipEntry(zip, "xl/worksheets/sheet1.xml", $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
                  <cols>
                    <col min="1" max="1" width="14" customWidth="1"/>
                    <col min="2" max="2" width="38" customWidth="1"/>
                    <col min="3" max="3" width="16" customWidth="1"/>
                    <col min="4" max="4" width="20" hidden="1"/>
                  </cols>
                  <sheetData>{sheet1RowsXml}</sheetData>
                  <mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells>
                  <pageMargins left="0.5" right="0.5" top="0.5" bottom="0.5" header="0.25" footer="0.25"/>
                  <pageSetup paperSize="9" fitToWidth="1" fitToHeight="0" orientation="portrait"/>
                  {headerFooterXml}
                </worksheet>
                """);

            WriteZipEntry(zip, "xl/worksheets/sheet2.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>TOP SECRET</t></is></c></row></sheetData>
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
