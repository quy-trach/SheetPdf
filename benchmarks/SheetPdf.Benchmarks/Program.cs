using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using SheetPdf;

string repoRoot = FindRepoRoot();
string goldenDir = Path.Combine(repoRoot, "samples", "golden");
string invoiceTemplatePath = Path.Combine(goldenDir, "01_invoice_vat.xlsx");
string reportTemplatePath = Path.Combine(goldenDir, "02_report_multipage.xlsx");

bool quickMode = args.Any(a => string.Equals(a, "--quick", StringComparison.OrdinalIgnoreCase));

Console.WriteLine("# SheetPdf Performance & Memory Benchmarks");
Console.WriteLine();
Console.WriteLine(string.Create(CultureInfo.InvariantCulture, $"- **Runtime:** {RuntimeInformation.FrameworkDescription}"));
Console.WriteLine(string.Create(CultureInfo.InvariantCulture, $"- **OS / Arch:** {RuntimeInformation.OSDescription} ({RuntimeInformation.ProcessArchitecture})"));
Console.WriteLine(string.Create(CultureInfo.InvariantCulture, $"- **CPU Cores:** {Environment.ProcessorCount}"));
Console.WriteLine(string.Create(CultureInfo.InvariantCulture, $"- **Mode:** {(quickMode ? "Quick" : "Full Enterprise Scale (up to 100,000 Excel rows / 20,000 PDF rows)")}"));
Console.WriteLine();

FontRegistry fonts = new FontRegistry().UseSystemFonts();
Console.WriteLine(string.Create(CultureInfo.InvariantCulture, $"- **Loaded TrueType Faces:** {fonts.RegisteredFonts.Count}"));
Console.WriteLine();

CompiledSheetTemplate invoiceBlueprint = SheetTemplate.Compile(invoiceTemplatePath);
CompiledSheetTemplate reportBlueprint = SheetTemplate.Compile(reportTemplatePath);

// JIT Warmup
Warmup(invoiceBlueprint, reportBlueprint, fonts);

Console.WriteLine("## 1. Invoice 2-in-1 Pipeline (`01_invoice_vat.xlsx`, PNG logo + Unicode + Live Formulas)");
Console.WriteLine();
Console.WriteLine("| Scenario | Iterations / Workers | Avg Latency | Throughput | Output Size | Allocated / Op |");
Console.WriteLine("|---|---:|---:|---:|---:|---:|");

RunInvoiceBenchmarks(invoiceBlueprint, fonts);

Console.WriteLine();
Console.WriteLine("## 2. Code-First Excel Export & Import Scaling (`ExcelExporter` + `ExcelImporter`, 7 columns)");
Console.WriteLine();
Console.WriteLine("| Rows | Export Time | Export Rate | `.xlsx` Size | Export Alloc | Import Time | Import Rate | Import Alloc |");
Console.WriteLine("|---:|---:|---:|---:|---:|---:|---:|---:|");

int[] excelScales = quickMode ? [1_000, 10_000] : [1_000, 10_000, 50_000, 100_000];
foreach (int rows in excelScales)
{
    RunExportImportScale(rows);
}

Console.WriteLine();
Console.WriteLine("## 3. Template Table Repeat Scaling (`02_report_multipage.xlsx` -> `.ToExcelBytes()`, with formula shifting)");
Console.WriteLine();
Console.WriteLine("| Rows | Render + Save Time | Throughput | `.xlsx` Size | Allocated |");
Console.WriteLine("|---:|---:|---:|---:|---:|");

int[] templateExcelScales = quickMode ? [1_000, 10_000] : [1_000, 10_000, 50_000, 100_000];
foreach (int rows in templateExcelScales)
{
    RunTemplateExcelScale(reportBlueprint, rows);
}

Console.WriteLine();
Console.WriteLine("## 4. Unified Template -> PDF Scaling (`02_report_multipage.xlsx` -> `.ToPdfBytes()`, TrueType Unicode + Live Formulas + Repeating Header)");
Console.WriteLine();
Console.WriteLine("| Rows | PDF Pages | Render + PDF Time | Pages/sec | `.pdf` Size | Allocated |");
Console.WriteLine("|---:|---:|---:|---:|---:|---:|");

int[] pdfScales = quickMode ? [1_000, 5_000] : [1_000, 5_000, 10_000, 20_000];
foreach (int rows in pdfScales)
{
    RunTemplatePdfScale(reportBlueprint, fonts, rows);
}

Console.WriteLine();
Console.WriteLine("## 5. Wide Dynamic-Column Report (Template + 76 Dynamic Styled Columns + AutoFit + Streaming Flush)");
Console.WriteLine();
Console.WriteLine("| Rows x Cols | Total Cells | Render | 76-Col SetCell | AutoFit | Save `.xlsx` | Total Time | `.xlsx` Size | Allocated |");
Console.WriteLine("|---|---:|---:|---:|---:|---:|---:|---:|---:|");

int[] wideScales = quickMode ? [1_000] : [1_000, 9_000];
foreach (int rows in wideScales)
{
    RunWideDynamicReportScale(reportBlueprint, rows, dynamicColumns: 76);
}

return 0;

static void Warmup(CompiledSheetTemplate invoiceBlueprint, CompiledSheetTemplate reportBlueprint, FontRegistry fonts)
{
    List<BenchmarkRow> sample = BuildBenchmarkRows(100);
    byte[] xlsx = ExcelExporter.WriteToBytes(sample);
    _ = ExcelImporter.Read<BenchmarkRow>(xlsx, new ExcelImportOptions { HeaderRow = 1, DataStartRow = 2 });

    RenderedWorkbook inv = invoiceBlueprint.Render(BuildInvoiceData(1));
    _ = inv.ToExcelBytes();
    _ = inv.ToPdfBytes(new PdfExportOptions { Fonts = fonts, FitToPagesWide = true });

    RenderedWorkbook rep = reportBlueprint.Render(BuildReportModel(100));
    _ = rep.ToExcelBytes();
    _ = rep.ToPdfBytes(new PdfExportOptions { Fonts = fonts, FitToPagesWide = true });
}

static void RunInvoiceBenchmarks(CompiledSheetTemplate blueprint, FontRegistry fonts)
{
    const int iterations = 100;
    object model = BuildInvoiceData(1);
    PdfExportOptions pdfOptions = new() { Fonts = fonts, PaperSize = PaperSize.A4, FitToPagesWide = true };

    // Excel-only
    ForceGc();
    long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
    Stopwatch sw = Stopwatch.StartNew();
    int excelSize = 0;
    for (int i = 0; i < iterations; i++)
    {
        excelSize = blueprint.Render(model).ToExcelBytes().Length;
    }

    sw.Stop();
    long allocExcel = (GC.GetTotalAllocatedBytes(precise: true) - allocBefore) / iterations;
    double avgExcelMs = sw.Elapsed.TotalMilliseconds / iterations;
    Console.WriteLine(string.Create(
        CultureInfo.InvariantCulture,
        $"| Single-Thread `.Render().ToExcelBytes()` | {iterations} | {avgExcelMs:F2} ms | {1000.0 / avgExcelMs:N0} docs/s | {FormatBytes(excelSize)} | {FormatBytes(allocExcel)} |"));

    // PDF-only
    ForceGc();
    allocBefore = GC.GetTotalAllocatedBytes(precise: true);
    sw.Restart();
    int pdfSize = 0;
    for (int i = 0; i < iterations; i++)
    {
        pdfSize = blueprint.Render(model).ToPdfBytes(pdfOptions).Length;
    }

    sw.Stop();
    long allocPdf = (GC.GetTotalAllocatedBytes(precise: true) - allocBefore) / iterations;
    double avgPdfMs = sw.Elapsed.TotalMilliseconds / iterations;
    Console.WriteLine(string.Create(
        CultureInfo.InvariantCulture,
        $"| Single-Thread `.Render().ToPdfBytes()` | {iterations} | {avgPdfMs:F2} ms | {1000.0 / avgPdfMs:N0} docs/s | {FormatBytes(pdfSize)} | {FormatBytes(allocPdf)} |"));

    // 32-Thread Parallel 2-in-1 (both Excel + PDF per request)
    const int parallelOps = 128;
    const int workers = 32;
    ForceGc();
    allocBefore = GC.GetTotalAllocatedBytes(precise: true);
    sw.Restart();
    Parallel.For(0, parallelOps, new ParallelOptions { MaxDegreeOfParallelism = workers }, i =>
    {
        RenderedWorkbook r = blueprint.Render(BuildInvoiceData(i + 1));
        _ = r.ToExcelBytes();
        _ = r.ToPdfBytes(pdfOptions);
    });
    sw.Stop();
    long allocPar = (GC.GetTotalAllocatedBytes(precise: true) - allocBefore) / parallelOps;
    double docsPerSec = parallelOps / sw.Elapsed.TotalSeconds;
    Console.WriteLine(string.Create(
        CultureInfo.InvariantCulture,
        $"| 32-Thread Parallel (`.ToExcel` + `.ToPdf`) | {parallelOps} ops / {workers} threads | {sw.Elapsed.TotalMilliseconds / parallelOps:F2} ms/op | {docsPerSec:N0} docs/s | {FormatBytes(excelSize + pdfSize)} | {FormatBytes(allocPar)} |"));
}

static void RunExportImportScale(int rowCount)
{
    List<BenchmarkRow> rows = BuildBenchmarkRows(rowCount);
    ExcelExportOptions exportOpts = new() { SheetName = "Ledger", FreezeHeaderRow = true, EnableAutoFilter = true };
    ExcelImportOptions importOpts = new() { SheetName = "Ledger", HeaderRow = 1, DataStartRow = 2 };

    ForceGc();
    long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
    Stopwatch sw = Stopwatch.StartNew();
    byte[] xlsx = ExcelExporter.WriteToBytes(rows, exportOpts);
    sw.Stop();
    long exportAlloc = GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
    double exportMs = sw.Elapsed.TotalMilliseconds;
    double exportRate = rowCount / sw.Elapsed.TotalSeconds;

    ForceGc();
    allocBefore = GC.GetTotalAllocatedBytes(precise: true);
    sw.Restart();
    ImportResult<BenchmarkRow> imported = ExcelImporter.Read<BenchmarkRow>(xlsx, importOpts);
    sw.Stop();
    long importAlloc = GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
    double importMs = sw.Elapsed.TotalMilliseconds;
    double importRate = rowCount / sw.Elapsed.TotalSeconds;

    if (!imported.IsValid || imported.Rows.Count != rowCount)
    {
        throw new InvalidOperationException($"Round-trip validation failed at {rowCount} rows (got {imported.Rows.Count}, errors={imported.Errors.Count}).");
    }

    Console.WriteLine(string.Create(
        CultureInfo.InvariantCulture,
        $"| {rowCount:N0} | {exportMs:N0} ms | {exportRate:N0} rows/s | {FormatBytes(xlsx.Length)} | {FormatBytes(exportAlloc)} | {importMs:N0} ms | {importRate:N0} rows/s | {FormatBytes(importAlloc)} |"));
}

static void RunTemplateExcelScale(CompiledSheetTemplate blueprint, int rowCount)
{
    object model = BuildReportModel(rowCount);

    ForceGc();
    long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
    Stopwatch sw = Stopwatch.StartNew();
    byte[] xlsx = blueprint.Render(model)
        .ReplaceText("XXX", "VN-HCM-01")
        .ReplaceText("YYYY/MM", "2026/12")
        .ToExcelBytes();
    sw.Stop();
    long alloc = GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
    double ms = sw.Elapsed.TotalMilliseconds;
    double rate = rowCount / sw.Elapsed.TotalSeconds;

    Console.WriteLine(string.Create(
        CultureInfo.InvariantCulture,
        $"| {rowCount:N0} | {ms:N0} ms | {rate:N0} rows/s | {FormatBytes(xlsx.Length)} | {FormatBytes(alloc)} |"));
}

static void RunTemplatePdfScale(CompiledSheetTemplate blueprint, FontRegistry fonts, int rowCount)
{
    object model = BuildReportModel(rowCount);
    PdfExportOptions pdfOpts = new() { Fonts = fonts, FitToPagesWide = true };

    ForceGc();
    long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
    Stopwatch sw = Stopwatch.StartNew();
    PdfDocument doc = blueprint.Render(model)
        .ReplaceText("XXX", "VN-HCM-01")
        .ReplaceText("YYYY/MM", "2026/12")
        .ToPdfDocument(pdfOpts);
    byte[] pdfBytes = doc.ToBytes();
    sw.Stop();
    long alloc = GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
    double ms = sw.Elapsed.TotalMilliseconds;
    double pagesPerSec = doc.Pages.Count / sw.Elapsed.TotalSeconds;

    Console.WriteLine(string.Create(
        CultureInfo.InvariantCulture,
        $"| {rowCount:N0} | {doc.Pages.Count:N0} | {ms:N0} ms | {pagesPerSec:N1} pages/s | {FormatBytes(pdfBytes.Length)} | {FormatBytes(alloc)} |"));
}

static void RunWideDynamicReportScale(CompiledSheetTemplate blueprint, int rowCount, int dynamicColumns)
{
    object model = BuildReportModel(rowCount);
    const int firstDynamicCol = 12;
    const int firstDataRow = 6;
    int totalRow = firstDataRow + rowCount;

    CellStyle groupStyle = new() { Bold = true, FontColor = new PdfColor(0, 0, 255) };
    CellStyle greenHeader = new CellStyle { BackgroundColor = new PdfColor(226, 239, 218), Bold = true }.WithAllBorders();
    CellStyle yellowHeader = new CellStyle { BackgroundColor = new PdfColor(255, 242, 204), Bold = true }.WithAllBorders();
    CellStyle decimalStyle = new() { NumberFormat = "#,##0.00000" };
    CellStyle amountStyle = new() { NumberFormat = "#,##0" };

    ForceGc();
    long allocBefore = GC.GetTotalAllocatedBytes(precise: true);
    Stopwatch totalSw = Stopwatch.StartNew();

    Stopwatch stepSw = Stopwatch.StartNew();
    RenderedWorkbook wb = blueprint.Render(model)
        .ReplaceText("XXX", "VN-HCM-01")
        .ReplaceText("YYYY/MM", "2026/12");
    double renderMs = stepSw.Elapsed.TotalMilliseconds;

    stepSw.Restart();
    for (int c = 0; c < dynamicColumns; c++)
    {
        int col = firstDynamicCol + c;
        bool isRate = c < 30;
        if (c is 0 or 15 or 30 or 55)
        {
            wb.SetCell(4, col, $"Category Group {(c / 15) + 1}", groupStyle);
        }

        wb.SetCell(5, col, $"Metric {c + 1:D2} - Synthetic Column", isRate ? greenHeader : yellowHeader);
        CellStyle valueStyle = isRate ? decimalStyle : amountStyle;
        decimal colSum = 0m;

        for (int r = 0; r < rowCount; r++)
        {
            decimal val = isRate ? ((r + c) % 40) * 0.25m : ((r % 50) + c) * 10_000m;
            colSum += val;
            wb.SetCell(firstDataRow + r, col, val, valueStyle);
        }

        wb.SetCell(totalRow, col, colSum, valueStyle);
    }

    double setCellMs = stepSw.Elapsed.TotalMilliseconds;

    stepSw.Restart();
    wb.AutoFitColumns();
    wb.AutoFitRows();
    double autoFitMs = stepSw.Elapsed.TotalMilliseconds;

    stepSw.Restart();
    byte[] xlsxBytes = wb.ToExcelBytes();
    double saveMs = stepSw.Elapsed.TotalMilliseconds;
    totalSw.Stop();

    long alloc = GC.GetTotalAllocatedBytes(precise: true) - allocBefore;
    long totalCells = (long)(rowCount + 2) * (11 + dynamicColumns);

    Console.WriteLine(string.Create(
        CultureInfo.InvariantCulture,
        $"| {rowCount:N0} x {11 + dynamicColumns} | {totalCells:N0} | {renderMs:N0} ms | {setCellMs:N0} ms | {autoFitMs:N0} ms | {saveMs:N0} ms | **{totalSw.Elapsed.TotalMilliseconds:N0} ms** | {FormatBytes(xlsxBytes.Length)} | {FormatBytes(alloc)} |"));
}

static void ForceGc()
{
    GC.Collect();
    GC.WaitForPendingFinalizers();
    GC.Collect();
}

static string FormatBytes(long bytes)
{
    if (bytes >= 1024L * 1024L)
    {
        return string.Create(CultureInfo.InvariantCulture, $"{bytes / (1024.0 * 1024.0):F2} MB");
    }

    return string.Create(CultureInfo.InvariantCulture, $"{bytes / 1024.0:F1} KB");
}

static List<BenchmarkRow> BuildBenchmarkRows(int count)
{
    List<BenchmarkRow> rows = new(count);
    DateTime start = new(2025, 1, 1);
    for (int i = 0; i < count; i++)
    {
        int seq = i + 1;
        rows.Add(new BenchmarkRow
        {
            EmployeeCode = seq.ToString("D6", CultureInfo.InvariantCulture),
            FullName = i % 2 == 0
                ? $"Nguyễn Văn An {seq} (阮文安)"
                : $"Trần Thị Hồng {seq} (陳氏紅)",
            Department = i % 3 == 0 ? "Tài chính Kế toán / 財務部" : "Sản xuất / 生產部",
            WorkDays = 20 + (i % 7),
            Allowance = 1_250_000m + ((i % 20) * 50_000m),
            HireDate = start.AddDays(i % 700),
            IsActive = i % 10 != 0
        });
    }

    return rows;
}

static object BuildInvoiceData(int seq) => new
{
    InvoiceNo = $"HD-2026-{seq:D5}",
    IssuedDate = new DateTime(2026, 12, 28),
    Customer = new
    {
        TaxCode = $"03188{seq:D5}",
        Name = $"Công ty Cổ phần Thương mại Đại Phát {seq} (大發貿易股份有限公司)",
        Department = "Tài chính Kế toán / 財務部",
        Address = "Số 88 Đường Nguyễn Huệ, Quận 1, TP. Hồ Chí Minh"
    },
    Reason = "Thanh toán hợp đồng phần mềm SheetPdf Enterprise / 支付軟體合約款項",
    Items = new[]
    {
        new { Description = "Bản quyền phần mềm quản lý chứng từ SheetPdf Enterprise", Unit = "Gói", Qty = 2, UnitPrice = 15_000_000m },
        new { Description = "Dịch vụ tích hợp biểu mẫu hóa đơn điện tử đa ngôn ngữ", Unit = "Lần", Qty = 1, UnitPrice = 8_500_000m },
        new { Description = "Đào tạo vận hành kỹ thuật (Việt - Trung - Anh)", Unit = "Buổi", Qty = 3, UnitPrice = 2_000_000m },
        new { Description = "Gói bảo trì & hỗ trợ SLA 24/7 trong 12 tháng", Unit = "Năm", Qty = 1, UnitPrice = 6_500_000m },
        new { Description = "Tối ưu hiệu năng xuất PDF dung lượng nhẹ", Unit = "Gói", Qty = 1, UnitPrice = 4_000_000m }
    },
    TotalAmount = 55_000_000m,
    PreparedBy = "Nguyễn Minh Quân",
    CheckedBy = "Trần Thị Thu Hà",
    ApprovedBy = "Đoàn Quốc Quý"
};

static object BuildReportModel(int rowCount)
{
    var items = new object[rowCount];
    DateTime baseDate = new(2026, 12, 1);
    for (int i = 0; i < rowCount; i++)
    {
        int seq = i + 1;
        items[i] = new
        {
            EmployeeId = $"00{seq:D6}",
            FullName = i % 2 == 0
                ? $"Nguyễn Văn An {seq} (阮文安)"
                : $"Trần Thị Hồng {seq} (陳氏紅)",
            Department = i % 3 == 0 ? "Kế toán / 會計部" : "Kỹ thuật / 技術研發部",
            WorkDate = baseDate.AddDays(i % 28),
            Note = i % 5 == 0
                ? "Tăng ca dây chuyền kiểm tra xuất khẩu / 加班出口品檢"
                : "Hoàn thành định mức / 正常班達成目標",
            Amount = 450_000m + ((i % 30) * 25_000m)
        };
    }

    return new
    {
        PrintDate = new DateTime(2026, 12, 28, 8, 30, 0),
        PrintBy = "Đoàn Quốc Quý",
        Items = items
    };
}

static string FindRepoRoot()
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

    throw new DirectoryNotFoundException("Could not locate SheetPdf.sln from benchmark output directory.");
}

internal sealed class BenchmarkRow
{
    [ExcelColumn("Employee Code", ColumnIndex = 1)]
    public string EmployeeCode { get; set; } = string.Empty;

    [ExcelColumn("Full Name", ColumnIndex = 2)]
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
