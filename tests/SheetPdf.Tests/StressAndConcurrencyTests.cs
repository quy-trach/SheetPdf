using System.Globalization;
using System.Text;
using SheetPdf.Bridge;
using SheetPdf.OpenXml;

namespace SheetPdf.Tests;

public sealed class StressAndConcurrencyTests
{
    private static readonly string RepoRoot = Path.GetFullPath(
        Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", ".."));

    private static readonly string GoldenDir = Path.Combine(RepoRoot, "samples", "golden");

    [Fact]
    public void ExcelExporter_And_Importer_5000Rows_RoundTripPreservesAllDataTypes()
    {
        const int rowCount = 5_000;
        List<StressEmployeeRow> source = BuildEmployeeRows(rowCount);

        byte[] xlsxBytes = ExcelExporter.WriteToBytes(source, new ExcelExportOptions
        {
            SheetName = "Payroll",
            FreezeHeaderRow = true,
            EnableAutoFilter = true
        });

        Assert.True(xlsxBytes.Length > 50_000, $"Expected multi-thousand-row archive, got {xlsxBytes.Length} bytes.");

        ImportResult<StressEmployeeRow> imported = ExcelImporter.Read<StressEmployeeRow>(xlsxBytes, new ExcelImportOptions
        {
            SheetName = "Payroll",
            HeaderRow = 1,
            DataStartRow = 2
        });

        Assert.True(imported.IsValid, $"Unexpected import errors: {imported.Errors.Count}");
        Assert.Empty(imported.Errors);
        Assert.Equal(rowCount, imported.Rows.Count);

        // Spot-check first, middle, and last records for exact leading-zero, Unicode, decimal, and date fidelity
        int[] indices = [0, 1, rowCount / 2, rowCount - 2, rowCount - 1];
        foreach (int idx in indices)
        {
            StressEmployeeRow expected = source[idx];
            StressEmployeeRow actual = imported.Rows[idx];

            Assert.Equal(expected.EmployeeCode, actual.EmployeeCode);
            Assert.Equal(expected.FullName, actual.FullName);
            Assert.Equal(expected.Department, actual.Department);
            Assert.Equal(expected.WorkDays, actual.WorkDays);
            Assert.Equal(expected.Allowance, actual.Allowance);
            Assert.Equal(expected.HireDate, actual.HireDate);
            Assert.Equal(expected.IsActive, actual.IsActive);
        }
    }

    [Fact]
    public void SheetTemplate_5000Rows_ToExcelAndPdf_EvaluatesFormulasAndPaginatesCleanly()
    {
        const int rowCount = 5_000;
        string templatePath = Path.Combine(GoldenDir, "02_report_multipage.xlsx");
        CompiledSheetTemplate blueprint = SheetTemplate.Compile(templatePath);

        var items = new object[rowCount];
        decimal expectedSum = 0m;
        DateTime baseDate = new(2026, 12, 1);
        for (int i = 0; i < rowCount; i++)
        {
            int seq = i + 1;
            decimal amount = 1_000_000m + ((seq % 25) * 50_000m);
            expectedSum += amount;

            items[i] = new
            {
                EmployeeId = $"00{seq:D5}",
                FullName = seq % 2 == 0
                    ? $"Nguyễn Văn Anh {seq} (阮文安)"
                    : $"Trần Thị Hồng {seq} (陳氏紅)",
                Department = seq % 3 == 0 ? "Kế toán / 會計部" : "Kỹ thuật / 技術部",
                WorkDate = baseDate.AddDays(seq % 28),
                Note = seq % 10 == 0 ? "Tăng ca cuối tuần / 加班" : "Bình thường / 正常",
                Amount = amount
            };
        }

        var model = new
        {
            PrintDate = new DateTime(2026, 12, 28, 8, 30, 0),
            PrintBy = "Đoàn Quốc Quý",
            Items = items
        };

        RenderedWorkbook rendered = blueprint.Render(model)
            .ReplaceText("XXX", "VN-HCM-01")
            .ReplaceText("YYYY/MM", "2026/12");
        byte[] xlsxBytes = rendered.ToExcelBytes();
        Assert.True(xlsxBytes.Length > 80_000);

        // Verify live formula evaluation over all 5,000 expanded rows (row 7..5006, summary row 5007)
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(xlsxBytes));
        WorksheetDescriptor sheet = wb.GetWorksheet();
        ExcelFormulaEvaluator eval = new(wb);

        int summaryRow = 7 + rowCount;
        double? evaluatedCount = eval.TryEvaluate(sheet, new CellAddress(summaryRow, 4));
        double? evaluatedSum = eval.TryEvaluate(sheet, new CellAddress(summaryRow, 6));

        Assert.Equal((double)rowCount, evaluatedCount);
        Assert.Equal((double)expectedSum, evaluatedSum);

        // Use portable Standard 14 registry so CI stays fast and identical on fontless Linux runners
        PdfDocument pdfDoc = rendered.ToPdfDocument(new PdfExportOptions
        {
            Fonts = new FontRegistry(),
            FitToPagesWide = true
        });

        Assert.True(pdfDoc.Pages.Count >= 100, $"Expected >= 100 PDF pages for 5,000 rows, got {pdfDoc.Pages.Count}.");

        byte[] pdfBytes = pdfDoc.ToBytes();
        AssertValidPdfEnvelope(pdfBytes);
    }

    [Fact]
    public void Concurrency_32ParallelRenders_SharedCompiledTemplateAndFontRegistry_AreThreadSafeAndDeterministic()
    {
        const int workerCount = 32;
        string invoiceTemplatePath = Path.Combine(GoldenDir, "01_invoice_vat.xlsx");

        // Shared immutable blueprint and shared thread-safe FontRegistry across all 32 workers
        CompiledSheetTemplate sharedTemplate = SheetTemplate.Compile(invoiceTemplatePath);
        FontRegistry sharedFonts = new FontRegistry().UseSystemFonts();

        byte[][] xlsxOutputs = new byte[workerCount][];
        byte[][] pdfOutputs = new byte[workerCount][];
        decimal[] expectedTotals = new decimal[workerCount];
        string[] expectedInvoiceNos = new string[workerCount];

        Parallel.For(0, workerCount, new ParallelOptions { MaxDegreeOfParallelism = workerCount }, i =>
        {
            int seq = i + 1;
            string invoiceNo = $"HD-2026-CONC-{seq:D4}";
            int qty1 = 1 + (seq % 5);
            int qty2 = 2 + (seq % 4);
            decimal price1 = 1_500_000m + (seq * 10_000m);
            decimal price2 = 850_000m;
            decimal total = (qty1 * price1) + (qty2 * price2);

            expectedInvoiceNos[i] = invoiceNo;
            expectedTotals[i] = total;

            var data = new
            {
                InvoiceNo = invoiceNo,
                IssuedDate = new DateTime(2026, 12, 1 + (seq % 28)),
                Customer = new
                {
                    TaxCode = $"03188{seq:D5}",
                    Name = $"Công ty TNHH Thương Mại {seq} (貿易公司)",
                    Department = "Kế toán / 會計部",
                    Address = $"Số {seq} Nguyễn Huệ, TP.HCM"
                },
                Reason = $"Thanh toán đợt {seq} / 第 {seq} 期付款",
                Items = new[]
                {
                    new { Description = $"Bản quyền SheetPdf Enterprise #{seq}", Unit = "Gói", Qty = qty1, UnitPrice = price1 },
                    new { Description = $"Hỗ trợ kỹ thuật đa ngôn ngữ #{seq}", Unit = "Tháng", Qty = qty2, UnitPrice = price2 }
                },
                TotalAmount = total,
                PreparedBy = $"Nhân viên {seq}",
                CheckedBy = "Trần Thị Thu Hà",
                ApprovedBy = "Đoàn Quốc Quý"
            };

            RenderedWorkbook rendered = sharedTemplate.Render(data);
            xlsxOutputs[i] = rendered.ToExcelBytes();
            pdfOutputs[i] = rendered.ToPdfBytes(new PdfExportOptions
            {
                Fonts = sharedFonts,
                PaperSize = PaperSize.A4,
                FitToPagesWide = true
            });
        });

        // Verify zero cross-thread corruption: each worker's workbook has its own InvoiceNo and exact formula total
        for (int i = 0; i < workerCount; i++)
        {
            Assert.NotNull(xlsxOutputs[i]);
            Assert.NotNull(pdfOutputs[i]);
            AssertValidPdfEnvelope(pdfOutputs[i]);

            WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(xlsxOutputs[i]));
            WorksheetDescriptor sheet = wb.GetWorksheet();

            bool foundInvoiceNo = wb.ReadWorksheetCells(sheet).Values.Any(c =>
                c.RawText.Contains(expectedInvoiceNos[i], StringComparison.Ordinal));
            Assert.True(foundInvoiceNo, $"Worker {i} output missing expected invoice number '{expectedInvoiceNos[i]}'.");

            ExcelFormulaEvaluator eval = new(wb);
            // 2 items -> rows 10..11, total formula at F12
            double? computedTotal = eval.TryEvaluate(sheet, CellAddress.Parse("F12"));
            Assert.Equal((double)expectedTotals[i], computedTotal);
        }

        // Verify deterministic PDF output: re-rendering worker #0 produces exact identical PDF bytes
        var deterministicData = new
        {
            InvoiceNo = expectedInvoiceNos[0],
            IssuedDate = new DateTime(2026, 12, 2),
            Customer = new
            {
                TaxCode = "0318800001",
                Name = "Công ty TNHH Thương Mại 1 (貿易公司)",
                Department = "Kế toán / 會計部",
                Address = "Số 1 Nguyễn Huệ, TP.HCM"
            },
            Reason = "Thanh toán đợt 1 / 第 1 期付款",
            Items = new[]
            {
                new { Description = "Bản quyền SheetPdf Enterprise #1", Unit = "Gói", Qty = 2, UnitPrice = 1_510_000m },
                new { Description = "Hỗ trợ kỹ thuật đa ngôn ngữ #1", Unit = "Tháng", Qty = 3, UnitPrice = 850_000m }
            },
            TotalAmount = expectedTotals[0],
            PreparedBy = "Nhân viên 1",
            CheckedBy = "Trần Thị Thu Hà",
            ApprovedBy = "Đoàn Quốc Quý"
        };

        byte[] repeatPdf = sharedTemplate.Render(deterministicData).ToPdfBytes(new PdfExportOptions
        {
            Fonts = sharedFonts,
            PaperSize = PaperSize.A4,
            FitToPagesWide = true
        });

        Assert.Equal(pdfOutputs[0], repeatPdf);
    }

    [Fact]
    public void Concurrency_32Parallel_ExportImportAndStandaloneConvert_SucceedWithoutContention()
    {
        const int workerCount = 32;
        FontRegistry sharedFonts = new FontRegistry();

        Parallel.For(0, workerCount, new ParallelOptions { MaxDegreeOfParallelism = workerCount }, i =>
        {
            int count = 50 + (i * 5);
            List<StressEmployeeRow> rows = BuildEmployeeRows(count, seedOffset: i * 1_000);

            byte[] xlsx = ExcelExporter.WriteToBytes(rows, new ExcelExportOptions { SheetName = "Data" });
            ImportResult<StressEmployeeRow> roundTrip = ExcelImporter.Read<StressEmployeeRow>(xlsx, new ExcelImportOptions
            {
                SheetName = "Data",
                HeaderRow = 1,
                DataStartRow = 2
            });

            Assert.True(roundTrip.IsValid);
            Assert.Equal(count, roundTrip.Rows.Count);
            Assert.Equal(rows[^1].EmployeeCode, roundTrip.Rows[^1].EmployeeCode);

            byte[] pdf = ExcelToPdfConverter.ConvertToBytes(xlsx, new PdfExportOptions
            {
                Fonts = sharedFonts,
                FitToPagesWide = true
            });

            AssertValidPdfEnvelope(pdf);
        });
    }

    [Fact]
    public void CultureInvariance_VietnameseCommaDecimalLocale_ProducesValidExcelAndPdf()
    {
        CultureInfo originalCulture = CultureInfo.CurrentCulture;
        CultureInfo originalUiCulture = CultureInfo.CurrentUICulture;

        try
        {
            CultureInfo viVn = CultureInfo.GetCultureInfo("vi-VN");
            CultureInfo.CurrentCulture = viVn;
            CultureInfo.CurrentUICulture = viVn;

            List<StressEmployeeRow> rows = BuildEmployeeRows(25);
            byte[] exported = ExcelExporter.WriteToBytes(rows, new ExcelExportOptions { SheetName = "VN" });

            ImportResult<StressEmployeeRow> imported = ExcelImporter.Read<StressEmployeeRow>(exported, new ExcelImportOptions
            {
                SheetName = "VN",
                HeaderRow = 1,
                DataStartRow = 2
            });

            Assert.True(imported.IsValid);
            Assert.Equal(25, imported.Rows.Count);
            Assert.Equal(rows[0].Allowance, imported.Rows[0].Allowance);

            string invoicePath = Path.Combine(GoldenDir, "01_invoice_vat.xlsx");
            RenderedWorkbook rendered = SheetTemplate.Compile(invoicePath).Render(new
            {
                InvoiceNo = "HD-VN-001",
                IssuedDate = new DateTime(2026, 12, 28),
                Customer = new
                {
                    TaxCode = "0312345678",
                    Name = "Công ty TNHH Việt Nam",
                    Department = "Kế toán",
                    Address = "TP. Hồ Chí Minh"
                },
                Reason = "Kiểm tra locale vi-VN",
                Items = new[]
                {
                    new { Description = "Dịch vụ phần mềm", Unit = "Gói", Qty = 2.5m, UnitPrice = 1_234_567.89m }
                },
                TotalAmount = 3_086_419.725m,
                PreparedBy = "A",
                CheckedBy = "B",
                ApprovedBy = "C"
            });

            byte[] xlsx = rendered.ToExcelBytes();
            PdfDocument pdfDoc = rendered.ToPdfDocument(new PdfExportOptions { Fonts = new FontRegistry(), FitToPagesWide = true });
            pdfDoc.CompressStreams = false;
            byte[] pdf = pdfDoc.ToBytes();
            AssertValidPdfEnvelope(pdf);

            // Verify raw exported sheet1.xml uses invariant decimal point (not vi-VN comma)
            XlsxPackage exportedPkg = XlsxPackage.Load(exported);
            string rawSheetXml = Encoding.UTF8.GetString(exportedPkg.GetPartBytes("xl/worksheets/sheet1.xml")!);
            Assert.Contains("<v>1250000.50</v>", rawSheetXml, StringComparison.Ordinal);
            Assert.DoesNotContain("<v>1250000,5", rawSheetXml, StringComparison.Ordinal);

            // Verify raw PDF operators never contain comma-formatted coordinates (e.g., "12,5 20,3 Td")
            string rawPdf = Encoding.Latin1.GetString(pdf);
            Assert.DoesNotContain(",5 ", rawPdf, StringComparison.Ordinal);
            Assert.DoesNotContain(" re W n\n,", rawPdf, StringComparison.Ordinal);

            // Verify OpenXML stored invariant decimal point (not comma) and formula evaluator computed exact result
            WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(xlsx));
            WorksheetDescriptor sheet = wb.GetWorksheet();
            ExcelFormulaEvaluator eval = new(wb);
            double? lineTotal = eval.TryEvaluate(sheet, CellAddress.Parse("F10"));
            Assert.NotNull(lineTotal);
            Assert.Equal(3_086_419.725, lineTotal.Value, precision: 3);
        }
        finally
        {
            CultureInfo.CurrentCulture = originalCulture;
            CultureInfo.CurrentUICulture = originalUiCulture;
        }
    }

    [Fact]
    public void PdfTextWrapper_AdditiveFastPath_MatchesReferenceCallbackPathExactly()
    {
        string[] samples =
        [
            "Short text",
            "Bản quyền phần mềm quản lý chứng từ doanh nghiệp SheetPdf Enterprise 2026",
            "Công ty Cổ phần Thương mại Đại Phát (大發貿易股份有限公司) — Thanh toán đợt 1\nGhi chú: Không tách chữ ghép.",
            "Supercalifragilisticexpialidocious-UltraLongUnbreakableIdentifier_1234567890",
            "   Leading and trailing   spaces   with\r\nCRLF breaks\n\nempty line"
        ];

        double[] widths = [25.0, 60.0, 120.0, 240.0];

        foreach (string text in samples)
        {
            foreach (double width in widths)
            {
                IReadOnlyList<string> fastStd = PdfTextWrapper.Wrap(text, width, 10.0, PdfStandardFont.Helvetica);
                IReadOnlyList<string> refStd = PdfTextWrapper.Wrap(text, width, s => PdfPageCanvas.MeasureTextWidth(s, 10.0, PdfStandardFont.Helvetica));
                Assert.Equal(refStd, fastStd);
            }
        }

        // Also validate fallback-chain additive fast path when system TrueType fonts are available
        FontRegistry registry = new FontRegistry().UseSystemFonts();
        if (registry.RegisteredFonts.Count > 0)
        {
            IReadOnlyList<PdfFont> chain = registry.ResolveChain();
            foreach (string text in samples)
            {
                foreach (double width in widths)
                {
                    IReadOnlyList<string> fastChain = PdfTextWrapper.Wrap(text, width, 10.0, chain);
                    IReadOnlyList<string> refChain = PdfTextWrapper.Wrap(text, width, s => FontRegistry.MeasureTextWidth(s, 10.0, chain));
                    Assert.Equal(refChain, fastChain);
                }
            }
        }
    }

    private static List<StressEmployeeRow> BuildEmployeeRows(int count, int seedOffset = 0)
    {
        List<StressEmployeeRow> rows = new(count);
        DateTime baseDate = new(2024, 1, 1);

        for (int i = 0; i < count; i++)
        {
            int id = seedOffset + i + 1;
            rows.Add(new StressEmployeeRow
            {
                EmployeeCode = id.ToString("D5", CultureInfo.InvariantCulture),
                FullName = i % 2 == 0
                    ? $"Nguyễn Minh Quân {id} / 林志明"
                    : $"Lê Thị Bảo Ngọc {id} / 張雅婷",
                Department = i % 3 == 0 ? "Tài chính / 財務部" : "Sản xuất / 生產部",
                WorkDays = 20 + (i % 7),
                Allowance = 1_250_000.50m + ((i % 15) * 100_000m),
                HireDate = baseDate.AddDays(i % 700),
                IsActive = i % 5 != 0
            });
        }

        return rows;
    }

    private static void AssertValidPdfEnvelope(byte[] pdfBytes)
    {
        Assert.True(pdfBytes.Length > 300, $"Expected valid PDF payload, got {pdfBytes.Length} bytes.");
        string header = Encoding.Latin1.GetString(pdfBytes, 0, 8);
        Assert.Equal("%PDF-1.4", header);

        int tailLen = Math.Min(64, pdfBytes.Length);
        string tail = Encoding.Latin1.GetString(pdfBytes, pdfBytes.Length - tailLen, tailLen);
        Assert.Contains("%%EOF", tail, StringComparison.Ordinal);
    }

    private sealed class StressEmployeeRow
    {
        [ExcelColumn("Employee Code", ColumnIndex = 1, Required = true)]
        public string EmployeeCode { get; set; } = string.Empty;

        [ExcelColumn("Full Name", ColumnIndex = 2, Required = true)]
        public string FullName { get; set; } = string.Empty;

        [ExcelColumn("Department", ColumnIndex = 3)]
        public string Department { get; set; } = string.Empty;

        [ExcelColumn("Work Days", ColumnIndex = 4)]
        public int WorkDays { get; set; }

        [ExcelColumn("Allowance", ColumnIndex = 5)]
        public decimal Allowance { get; set; }

        [ExcelColumn("Hire Date", ColumnIndex = 6)]
        public DateTime HireDate { get; set; }

        [ExcelColumn("Active", ColumnIndex = 7)]
        public bool IsActive { get; set; }
    }
}
