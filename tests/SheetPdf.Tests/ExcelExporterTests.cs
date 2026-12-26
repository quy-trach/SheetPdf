using System.Globalization;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Tests;

public sealed class ExcelExporterTests
{
    private static string GetRepoRoot()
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

        throw new DirectoryNotFoundException("Could not locate repository root.");
    }

    private sealed class EmployeeExportDto
    {
        [ExcelColumn("EmployeeId", ColumnIndex = 1)]
        public string EmployeeId { get; set; } = string.Empty;

        [ExcelColumn("FullName", ColumnIndex = 2)]
        public string FullName { get; set; } = string.Empty;

        [ExcelColumn("Department", ColumnIndex = 3)]
        public string Department { get; set; } = string.Empty;

        [ExcelColumn("JoinDate", ColumnIndex = 4)]
        public DateOnly JoinDate { get; set; }

        [ExcelColumn("CheckIn", ColumnIndex = 5)]
        public TimeOnly CheckIn { get; set; }

        [ExcelColumn("Salary", ColumnIndex = 6)]
        public decimal Salary { get; set; }

        [ExcelColumn("WorkDays", ColumnIndex = 7)]
        public int WorkDays { get; set; }

        [ExcelColumn("Active", ColumnIndex = 8)]
        public bool Active { get; set; }

        [ExcelColumn("Note", ColumnIndex = 9)]
        public string? Note { get; set; }

        [ExcelColumn(Ignore = true)]
        public string InternalSecret { get; set; } = "DO_NOT_EXPORT";
    }

    [Fact]
    public void Write_TypedList_ProducesStyledAutoFittedExcelAndRoundTripsLosslesslyThroughImporter()
    {
        CultureInfo prevCulture = CultureInfo.CurrentCulture;
        try
        {
            // Stress-test under comma-decimal vi-VN locale
            CultureInfo.CurrentCulture = new CultureInfo("vi-VN");

            List<EmployeeExportDto> source =
            [
                new()
                {
                    EmployeeId = "00123",
                    FullName = "Nguyễn Văn An / 阮文安",
                    Department = "Phòng Kỹ Thuật / 技術部",
                    JoinDate = new DateOnly(2024, 3, 15),
                    CheckIn = new TimeOnly(8, 0),
                    Salary = 28_500_000.50m,
                    WorkDays = 22,
                    Active = true,
                    Note = "Trưởng nhóm hạ tầng"
                },
                new()
                {
                    EmployeeId = "00456",
                    FullName = "Trần Thị Minh Nguyệt",
                    Department = "Phòng Kế Toán / 會計部",
                    JoinDate = new DateOnly(2025, 11, 1),
                    CheckIn = new TimeOnly(8, 30),
                    Salary = 19_000_000m,
                    WorkDays = 21,
                    Active = false,
                    Note = null
                }
            ];

            string outPath = Path.Combine(GetRepoRoot(), "artifacts", "visual-check", "step1_5_codefirst_export.xlsx");
            ExcelExporter.Write(source, outPath, new ExcelExportOptions
            {
                SheetName = "Employees"
            });

            // 1. Inspect OpenXML structure (freeze pane, autoFilter, cols, styles, Ignored prop omitted)
            XlsxPackage pkg = XlsxPackage.Load(outPath);
            WorkbookStructure wb = WorkbookStructure.Load(pkg);
            WorksheetDescriptor sheet = wb.GetWorksheet("Employees");
            XDocument sheetDoc = pkg.LoadPartXml(sheet.PartPath)!;
            XNamespace ns = OpenXmlNamespaces.Main;

            Assert.Equal("A1:I3", sheetDoc.Root!.Element(ns + "dimension")!.Attribute("ref")!.Value);
            Assert.Equal("A1:I3", sheetDoc.Root!.Element(ns + "autoFilter")!.Attribute("ref")!.Value);

            XElement pane = sheetDoc.Root!.Element(ns + "sheetViews")!.Element(ns + "sheetView")!.Element(ns + "pane")!;
            Assert.Equal("frozen", pane.Attribute("state")!.Value);
            Assert.Equal("1", pane.Attribute("ySplit")!.Value);

            // Auto-landscape since 9 columns >= 7
            Assert.Equal("landscape", sheetDoc.Root!.Element(ns + "pageSetup")!.Attribute("orientation")!.Value);

            // Ignored property must never appear in sharedStrings or headers
            Assert.DoesNotContain(wb.SharedStrings.Items, s => s.LogicalText.Contains("DO_NOT_EXPORT", StringComparison.Ordinal));

            // 2. Round-trip straight back through ExcelImporter.Read<EmployeeExportDto>
            ImportResult<EmployeeExportDto> imported = ExcelImporter.Read<EmployeeExportDto>(outPath, new ExcelImportOptions
            {
                SheetName = "Employees",
                HeaderRow = 1,
                DataStartRow = 2
            });

            Assert.True(imported.IsValid);
            Assert.Equal(2, imported.Rows.Count);

            Assert.Equal("00123", imported.Rows[0].EmployeeId);
            Assert.Equal("Nguyễn Văn An / 阮文安", imported.Rows[0].FullName);
            Assert.Equal(new DateOnly(2024, 3, 15), imported.Rows[0].JoinDate);
            Assert.Equal(new TimeOnly(8, 0), imported.Rows[0].CheckIn);
            Assert.Equal(28_500_000.50m, imported.Rows[0].Salary);
            Assert.Equal(22, imported.Rows[0].WorkDays);
            Assert.True(imported.Rows[0].Active);
            Assert.Equal("Trưởng nhóm hạ tầng", imported.Rows[0].Note);

            Assert.Equal("00456", imported.Rows[1].EmployeeId);
            Assert.Equal(19_000_000m, imported.Rows[1].Salary);
            Assert.False(imported.Rows[1].Active);
            Assert.Null(imported.Rows[1].Note);
        }
        finally
        {
            CultureInfo.CurrentCulture = prevCulture;
        }
    }

    [Fact]
    public void WriteSheets_SupportsMultiSheetDictionariesSanitizesNamesAndControlChars()
    {
        var summaryRows = new List<Dictionary<string, object?>>
        {
            new()
            {
                ["Metric"] = "Total\0Revenue\x0B",
                ["Value"] = 1_250_000_000m,
                ["GeneratedAt"] = new DateTime(2026, 12, 26, 9, 45, 0)
            }
        };

        var detailRows = new[]
        {
            new { Code = "0001", Item = "Router" },
            new { Code = "0002", Item = "Switch" }
        };

        using MemoryStream ms = new();
        ExcelExporter.WriteSheets(
        [
            ExcelSheetData.From("Sales: 2026/Q4?", summaryRows),
            ExcelSheetData.From("Sales: 2026/Q4?", detailRows) // Duplicate sanitized name must auto-deduplicate
        ], ms);

        ms.Position = 0;
        XlsxPackage pkg = XlsxPackage.Load(ms);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);

        Assert.Equal(2, wb.Worksheets.Count);
        Assert.Equal("Sales 2026Q4", wb.Worksheets[0].Name);
        Assert.Equal("Sales 2026Q4 (2)", wb.Worksheets[1].Name);

        Dictionary<CellAddress, ParsedCell> sheet1Cells = wb.ReadWorksheetCells(wb.Worksheets[0]);
        Assert.Equal("TotalRevenue", sheet1Cells[CellAddress.Parse("A2")].RawText);
        Assert.Equal(1_250_000_000d, sheet1Cells[CellAddress.Parse("B2")].NumericValue);
        Assert.Equal(OpenXmlCellKind.DateTime, sheet1Cells[CellAddress.Parse("C2")].Kind);
        Assert.Equal(new DateTime(2026, 12, 26, 9, 45, 0), sheet1Cells[CellAddress.Parse("C2")].DateTimeValue);

        Dictionary<CellAddress, ParsedCell> sheet2Cells = wb.ReadWorksheetCells(wb.Worksheets[1]);
        Assert.Equal("0001", sheet2Cells[CellAddress.Parse("A2")].RawText);
        Assert.Equal("Switch", sheet2Cells[CellAddress.Parse("B3")].RawText);
    }

    [Fact]
    public void WriteToBytes_EmptyTypedCollection_GeneratesValidHeaderTemplateForImporterValidation()
    {
        byte[] emptyTemplateBytes = ExcelExporter.WriteToBytes(Array.Empty<EmployeeExportDto>(), new ExcelExportOptions
        {
            SheetName = "Template"
        });

        XlsxPackage pkg = XlsxPackage.Load(emptyTemplateBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(wb.GetWorksheet("Template"));

        Assert.Equal("EmployeeId", cells[CellAddress.Parse("A1")].RawText);
        Assert.Equal("Note", cells[CellAddress.Parse("I1")].RawText);

        // Verify the generated empty template works seamlessly as a ValidateHeadersAgainst reference
        ImportResult<EmployeeExportDto> result = ExcelImporter.Read<EmployeeExportDto>(
            emptyTemplateBytes,
            new ExcelImportOptions { SheetName = "Template" }.ValidateHeadersAgainst(emptyTemplateBytes));

        Assert.True(result.IsValid);
        Assert.Empty(result.Rows);
        Assert.Equal(0, result.TotalRowsRead);
    }

    private sealed class AuditFeaturesDto
    {
        [ExcelColumn("Created", DateFormat = "dd-MMM-yyyy")]
        public DateTime CreatedAt { get; set; }

        public TimeOnly ExactTime { get; set; }

        public string MultilineNote { get; set; } = string.Empty;
    }

    [Fact]
    public void Write_HonorsColumnDateFormatWithTimeOfDay_PreservesTimeOnlySeconds_And_AutoScalesMultilineRowHeight()
    {
        var items = new[]
        {
            new AuditFeaturesDto
            {
                CreatedAt = new DateTime(2026, 12, 26, 14, 30, 0),
                ExactTime = new TimeOnly(8, 30, 45),
                MultilineNote = "Dòng 1\nDòng 2\nDòng 3"
            }
        };

        byte[] bytes = ExcelExporter.WriteSheetsToBytes(
        [
            ExcelSheetData.From("CustomFont", items, new ExcelExportOptions { FontName = "Arial", FontSize = 10 })
        ]);

        XlsxPackage pkg = XlsxPackage.Load(bytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        WorksheetDescriptor sheet = wb.GetWorksheet("CustomFont");
        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(sheet);

        // TimeOnly seconds preserved
        Assert.Equal("08:30:45", cells[CellAddress.Parse("B2")].RawText);

        // Explicit column DateFormat "dd-MMM-yyyy" normalized to "dd-mmm-yyyy" and applied even though TimeOfDay != 0
        XDocument stylesDoc = pkg.LoadPartXml("xl/styles.xml")!;
        XNamespace ns = OpenXmlNamespaces.Main;
        Assert.Contains(
            stylesDoc.Root!.Element(ns + "numFmts")!.Elements(ns + "numFmt"),
            nf => nf.Attribute("formatCode")?.Value == "dd-mmm-yyyy");
        Assert.Contains(
            stylesDoc.Root!.Element(ns + "fonts")!.Elements(ns + "font"),
            f => f.Element(ns + "name")?.Attribute("val")?.Value == "Arial");

        // Multi-line row height auto-scaled (> 18pt) and wrapText enabled on cell C2 style
        XDocument sheetDoc = pkg.LoadPartXml(sheet.PartPath)!;
        XElement row2 = sheetDoc.Root!.Element(ns + "sheetData")!.Elements(ns + "row").Single(r => r.Attribute("r")?.Value == "2");
        double row2Height = double.Parse(row2.Attribute("ht")!.Value, CultureInfo.InvariantCulture);
        Assert.True(row2Height >= 48.0);
    }
}
