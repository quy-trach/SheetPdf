using System.ComponentModel.DataAnnotations;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using SheetPdf.OpenXml;
using SheetPdf.Template;

namespace SheetPdf.Tests;

public sealed class FormattersAndImportTests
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

    private static string GetGoldenPath(string fileName) =>
        Path.Combine(GetRepoRoot(), "samples", "golden", fileName);

    [Theory]
    [InlineData(0, null, "Không đồng")]
    [InlineData(5, null, "Năm đồng")]
    [InlineData(10, null, "Mười đồng")]
    [InlineData(11, null, "Mười một đồng")]
    [InlineData(14, null, "Mười bốn đồng")]
    [InlineData(15, null, "Mười lăm đồng")]
    [InlineData(21, null, "Hai mươi mốt đồng")]
    [InlineData(24, null, "Hai mươi tư đồng")]
    [InlineData(25, null, "Hai mươi lăm đồng")]
    [InlineData(105, null, "Một trăm linh năm đồng")]
    [InlineData(1005, null, "Một nghìn không trăm linh năm đồng")]
    [InlineData(1_500_000, null, "Một triệu năm trăm nghìn đồng")]
    [InlineData(1_005_000, null, "Một triệu không trăm linh năm nghìn đồng")]
    [InlineData(108_500_000, null, "Một trăm linh tám triệu năm trăm nghìn đồng")]
    [InlineData(-1_500_000, null, "Âm một triệu năm trăm nghìn đồng")]
    [InlineData(1_500_000_000_000, null, "Một nghìn năm trăm tỷ đồng")]
    [InlineData(250, "USD", "Hai trăm năm mươi USD")]
    [InlineData(250, "", "Hai trăm năm mươi")]
    public void VietnameseNumberToWords_MatchesAccountingGrammarRules(decimal amount, string? unit, string expected)
    {
        string actual = NumberToWordsConverter.ToVietnamese(amount, unit);
        Assert.Equal(expected, actual);
    }

    [Fact]
    public void VietnameseNumberToWords_HandlesTrailingSqlZerosAndFractionalDecimals()
    {
        // SQL Server decimal(18,2) trailing .00 must not emit "phẩy"
        Assert.Equal("Bốn mươi tám triệu năm trăm nghìn đồng", NumberToWordsConverter.ToVietnamese(48_500_000.00m, null));
        Assert.Equal("Một trăm hai mươi lăm phẩy năm USD", NumberToWordsConverter.ToVietnamese(125.50m, "USD"));
        Assert.Equal("Mười phẩy không năm đồng", NumberToWordsConverter.ToVietnamese(10.05m, null));
    }

    [Theory]
    [InlineData(0, null, "Zero")]
    [InlineData(19, null, "Nineteen")]
    [InlineData(21, null, "Twenty-one")]
    [InlineData(105, null, "One hundred five")]
    [InlineData(1_500_000, null, "One million five hundred thousand")]
    [InlineData(108_500_000, "VND", "One hundred eight million five hundred thousand VND")]
    [InlineData(-42, "USD", "Minus forty-two USD")]
    [InlineData(125.5, "USD", "One hundred twenty-five USD and fifty cents")]
    [InlineData(1.01, "dollars", "One dollar and one cent")]
    [InlineData(1, "dollars", "One dollar")]
    [InlineData(-0.004, "USD", "Zero USD")]
    [InlineData(12.34, null, "Twelve point three four")]
    public void EnglishNumberToWords_FormatsIntegersCurrencyCentsAndDecimals(decimal amount, string? unit, string expected)
    {
        string actual = NumberToWordsConverter.ToEnglish(amount, unit);
        Assert.Equal(expected, actual);
    }

    [Fact]
    public void BuiltInFormatters_CurrencyViWordsEnWords_WorkDirectlyInTemplatesWithoutRegistration()
    {
        byte[] template = BuildMinimalImportWorkbook(
            sheet1Xml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1">
                      <c r="A1" t="s"><v>0</v></c>
                      <c r="B1" t="s"><v>1</v></c>
                      <c r="C1" t="s"><v>2</v></c>
                      <c r="D1" t="s"><v>3</v></c>
                      <c r="E1" t="s"><v>4</v></c>
                      <c r="F1" t="s"><v>5</v></c>
                    </row>
                  </sheetData>
                </worksheet>
                """,
            sharedStringsXml: """
                <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="6" uniqueCount="6">
                  <si><t>{{Whole|currency}}</t></si>
                  <si><t>{{Cents|currency:USD}}</t></si>
                  <si><t>{{Whole|currency:vi-VN}}</t></si>
                  <si><t>{{Cents|currency:$}}</t></si>
                  <si><t>{{Whole|vi_words:đồng chẵn}}</t></si>
                  <si><t>{{Cents|en_words:USD}}</t></si>
                </sst>
                """);

        byte[] rendered = SheetTemplate.Render(template, new { Whole = 1_500_000m, Cents = 1_250.5m }).ToExcelBytes();
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(rendered));
        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(wb.Worksheets[0]);

        Assert.Equal("1,500,000", cells[CellAddress.Parse("A1")].RawText);
        Assert.Equal("1,250.50 USD", cells[CellAddress.Parse("B1")].RawText);
        Assert.Equal("1.500.000", cells[CellAddress.Parse("C1")].RawText);
        Assert.Equal("$1,250.50", cells[CellAddress.Parse("D1")].RawText);
        Assert.Equal("Một triệu năm trăm nghìn đồng chẵn", cells[CellAddress.Parse("E1")].RawText);
        Assert.Equal("One thousand two hundred fifty USD and fifty cents", cells[CellAddress.Parse("F1")].RawText);
    }

    [Fact]
    public void Render_InvoiceGoldenSample_UsesBuiltInViWordsFormatterWithZeroCustomRegistration()
    {
        var items = new[]
        {
            new { Description = "Switch Core Layer-3 24-Port SFP+", Unit = "Bộ", Qty = 2, UnitPrice = 18_500_000m },
            new { Description = "Firewall Appliance HA Pair / 防火牆設備", Unit = "Cụm", Qty = 1, UnitPrice = 32_000_000m },
            new { Description = "Access Point Wi-Fi 7 Enterprise", Unit = "Cái", Qty = 6, UnitPrice = 4_250_000m },
            new { Description = "Cáp quang Single-Mode OS2 10G", Unit = "Cuộn", Qty = 3, UnitPrice = 1_800_000m },
            new { Description = "Dịch vụ cấu hình & nghiệm thu VLAN", Unit = "Gói", Qty = 1, UnitPrice = 8_600_000m }
        };

        var model = new
        {
            InvoiceNo = "INV-2026-V010",
            IssuedDate = new DateTime(2026, 12, 26),
            Customer = new
            {
                TaxCode = "0316889900",
                Name = "Công ty TNHH Công Nghệ Sao Khuê",
                Department = "Phòng Hạ Tầng IT / 資訊部",
                Address = "88 Lê Lợi, Quận 1, TP. Hồ Chí Minh"
            },
            Reason = "Nghiệm thu hoàn thiện Phase 1 (v0.1.0)",
            TotalAmount = items.Sum(i => i.Qty * i.UnitPrice), // 108,500,000
            PreparedBy = "Nguyễn Văn An",
            CheckedBy = "Trần Thị Bình",
            ApprovedBy = "Lê Hoàng Nam",
            Items = items
        };

        // Zero custom TemplateOptions needed: built-in vi_words is registered out-of-the-box
        string outPath = Path.Combine(GetRepoRoot(), "artifacts", "visual-check", "step1_4_invoice_v010_complete.xlsx");
        SheetTemplate.Render(GetGoldenPath("01_invoice_vat.xlsx"), model).ToExcel(outPath);

        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(outPath));
        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(wb.GetWorksheet("Invoice"));

        Assert.Equal(
            "Bằng chữ / 金額大寫 / In words: Một trăm linh tám triệu năm trăm nghìn đồng",
            cells[CellAddress.Parse("A16")].RawText);
        Assert.Equal("SUM(F10:F14)", cells[CellAddress.Parse("F15")].Formula);
    }

    private sealed class GoldenLeaveImportRow
    {
        [ExcelColumn(Required = true)]
        public string EmployeeId { get; set; } = string.Empty;

        public string FullName { get; set; } = string.Empty;

        public DateTime StartDate { get; set; }

        public string? StartTime { get; set; }

        public decimal Days { get; set; }

        public string? Note { get; set; }
    }

    [Fact]
    public void Import_GoldenSample03_PreservesLeadingZerosParsesDualDatesAndReportsExactCellErrors()
    {
        CultureInfo prevCulture = CultureInfo.CurrentCulture;
        try
        {
            // Verify locale-independence under comma-decimal vi-VN server locale
            CultureInfo.CurrentCulture = new CultureInfo("vi-VN");

            string goldenPath = GetGoldenPath("03_import_cases.xlsx");
            ExcelImportOptions options = new ExcelImportOptions
            {
                SheetName = "Data",
                HeaderRow = 2,
                DataStartRow = 4
            }.ValidateHeadersAgainst(goldenPath);

            ImportResult<GoldenLeaveImportRow> result = ExcelImporter.Read<GoldenLeaveImportRow>(goldenPath, options);

            Assert.False(result.HeaderMismatch);
            Assert.False(result.IsValid);
            Assert.Equal(6, result.TotalRowsRead); // Rows 4..9
            Assert.Equal(4, result.Rows.Count);    // Rows 4, 5, 6, 7 valid
            Assert.Equal(2, result.Errors.Count);  // Row 8 A8 (missing EmployeeId) & Row 9 C9 ("abc" invalid date)

            // Row 4: OADate 46357 (2026-12-01), leading-zero "00123" & "0800"
            GoldenLeaveImportRow r4 = result.Rows[0];
            Assert.Equal("00123", r4.EmployeeId);
            Assert.Equal("Nguyễn Văn An", r4.FullName);
            Assert.Equal(new DateTime(2026, 12, 1), r4.StartDate);
            Assert.Equal("0800", r4.StartTime);
            Assert.Equal(1m, r4.Days);
            Assert.Equal("Phép năm / 年假", r4.Note);

            // Row 5: String date "2026/12/25", blank Note cell F5
            GoldenLeaveImportRow r5 = result.Rows[1];
            Assert.Equal("00456", r5.EmployeeId);
            Assert.Equal(new DateTime(2026, 12, 25), r5.StartDate);
            Assert.Equal("1330", r5.StartTime);
            Assert.Equal(0.5m, r5.Days);
            Assert.Null(r5.Note);

            // Row 6: Alphanumeric ID & 1.5 decimal
            GoldenLeaveImportRow r6 = result.Rows[2];
            Assert.Equal("A0789", r6.EmployeeId);
            Assert.Equal(new DateTime(2026, 12, 15), r6.StartDate);
            Assert.Equal("0730", r6.StartTime);
            Assert.Equal(1.5m, r6.Days);

            // Row 7: Leading-zero "01010" & negative decimal -0.5
            GoldenLeaveImportRow r7 = result.Rows[3];
            Assert.Equal("01010", r7.EmployeeId);
            Assert.Equal(new DateTime(2026, 12, 20), r7.StartDate);
            Assert.Equal("0900", r7.StartTime);
            Assert.Equal(-0.5m, r7.Days);

            // Structured Error #1: Row 8 A8 missing required EmployeeId
            ImportCellError err1 = result.Errors[0];
            Assert.Equal(8, err1.RowNumber);
            Assert.Equal("EmployeeId", err1.ColumnName);
            Assert.Equal("A8", err1.CellAddress);
            Assert.Null(err1.RawValue);

            // Structured Error #2: Row 9 C9 invalid date "abc"
            ImportCellError err2 = result.Errors[1];
            Assert.Equal(9, err2.RowNumber);
            Assert.Equal("StartDate", err2.ColumnName);
            Assert.Equal("C9", err2.CellAddress);
            Assert.Equal("abc", err2.RawValue);
        }
        finally
        {
            CultureInfo.CurrentCulture = prevCulture;
        }
    }

    [Fact]
    public void Import_ValidateHeadersAgainstTemplate_DetectsSwappedOrRenamedHeadersWithoutThrowing()
    {
        byte[] referenceTemplate = BuildMinimalImportWorkbook(
            sheet1Xml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1">
                      <c r="A1" t="s"><v>0</v></c>
                      <c r="B1" t="s"><v>1</v></c>
                      <c r="C1" t="s"><v>2</v></c>
                    </row>
                  </sheetData>
                </worksheet>
                """,
            sharedStringsXml: """
                <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="3">
                  <si><t>EmployeeId</t></si>
                  <si><t>StartDate</t></si>
                  <si><t>Days</t></si>
                </sst>
                """);

        // Tampered upload swapped B1 and C1
        byte[] tamperedUpload = BuildMinimalImportWorkbook(
            sheet1Xml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1">
                      <c r="A1" t="s"><v>0</v></c>
                      <c r="B1" t="s"><v>2</v></c>
                      <c r="C1" t="s"><v>1</v></c>
                    </row>
                    <row r="2">
                      <c r="A2" t="s"><v>3</v></c>
                    </row>
                  </sheetData>
                </worksheet>
                """,
            sharedStringsXml: """
                <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4">
                  <si><t>EmployeeId</t></si>
                  <si><t>StartDate</t></si>
                  <si><t>Days</t></si>
                  <si><t>001</t></si>
                </sst>
                """);

        using MemoryStream templateStream = new(referenceTemplate);
        using MemoryStream uploadStream = new(tamperedUpload);

        ExcelImportOptions options = new ExcelImportOptions
        {
            HeaderRow = 1,
            DataStartRow = 2
        }.ValidateHeadersAgainst(templateStream);

        ImportResult<GoldenLeaveImportRow> result = ExcelImporter.Read<GoldenLeaveImportRow>(uploadStream, options);

        Assert.True(result.HeaderMismatch);
        Assert.False(result.IsValid);
        Assert.Empty(result.Rows);
        Assert.Equal(2, result.Errors.Count);
        Assert.Equal("B1", result.Errors[0].CellAddress);
        Assert.Equal("StartDate", result.Errors[0].ColumnName);
        Assert.Equal("C1", result.Errors[1].CellAddress);
        Assert.Equal("Days", result.Errors[1].ColumnName);
    }

    private enum ImportApprovalStatus
    {
        Pending = 0,
        Approved = 1,
        Rejected = 2
    }

    private sealed class RichTypesImportDto
    {
        [Required]
        [ExcelColumn("Code")]
        public string ItemCode { get; set; } = string.Empty;

        public DateOnly EffectiveDate { get; set; }

        public TimeOnly CheckInTime { get; set; }

        public int Quantity { get; set; }

        public bool IsActive { get; set; }

        public ImportApprovalStatus Status { get; set; }

        public Guid? ReferenceId { get; set; }

        [ExcelColumn(Ignore = true)]
        public string IgnoredProp { get; set; } = "KEEP";
    }

    [Fact]
    public void Import_TypedConversions_SkipsBlankRowsRejectsFractionalIntAndUndefinedEnumValues()
    {
        Guid sampleGuid = Guid.Parse("12345678-1234-1234-1234-123456789abc");
        byte[] workbook = BuildMinimalImportWorkbook(
            sheet1Xml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1">
                      <c r="A1" t="s"><v>0</v></c>
                      <c r="B1" t="s"><v>1</v></c>
                      <c r="C1" t="s"><v>2</v></c>
                      <c r="D1" t="s"><v>3</v></c>
                      <c r="E1" t="s"><v>4</v></c>
                      <c r="F1" t="s"><v>5</v></c>
                      <c r="G1" t="s"><v>6</v></c>
                    </row>
                    <row r="2">
                      <c r="A2"><v>123456789012</v></c>
                      <c r="B2"><v>46357</v></c>
                      <c r="C2" t="s"><v>7</v></c>
                      <c r="D2"><v>42</v></c>
                      <c r="E2" t="s"><v>8</v></c>
                      <c r="F2" t="s"><v>9</v></c>
                      <c r="G2" t="s"><v>10</v></c>
                    </row>
                    <row r="3">
                      <c r="A3" s="1"/><c r="B3" s="1"/><c r="C3" s="1"/>
                    </row>
                    <row r="4">
                      <c r="A4" t="s"><v>11</v></c>
                      <c r="B4" t="s"><v>12</v></c>
                      <c r="C4" t="s"><v>7</v></c>
                      <c r="D4"><v>1.5</v></c>
                      <c r="E4" t="b"><v>1</v></c>
                      <c r="F4"><v>999</v></c>
                      <c r="G4" t="e"><v>#DIV/0!</v></c>
                    </row>
                  </sheetData>
                </worksheet>
                """,
            sharedStringsXml: $"""
                <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="13" uniqueCount="13">
                  <si><t>Code</t></si>
                  <si><t>EffectiveDate</t></si>
                  <si><t>CheckInTime</t></si>
                  <si><t>Quantity</t></si>
                  <si><t>IsActive</t></si>
                  <si><t>Status</t></si>
                  <si><t>ReferenceId</t></si>
                  <si><t>0830</t></si>
                  <si><t>yes</t></si>
                  <si><t>approved</t></si>
                  <si><t>{sampleGuid}</t></si>
                  <si><t>SKU-02</t></si>
                  <si><t>26/12/2026</t></si>
                </sst>
                """);

        ImportResult<RichTypesImportDto> result = ExcelImporter.Read<RichTypesImportDto>(workbook);

        // Blank bordered Row 3 skipped -> TotalRowsRead = 2 (Rows 2 and 4)
        Assert.Equal(2, result.TotalRowsRead);
        Assert.Single(result.Rows);

        RichTypesImportDto row2 = result.Rows[0];
        Assert.Equal("123456789012", row2.ItemCode); // No scientific notation!
        Assert.Equal(new DateOnly(2026, 12, 1), row2.EffectiveDate); // OADate parsed even with General style
        Assert.Equal(new TimeOnly(8, 30), row2.CheckInTime);
        Assert.Equal(42, row2.Quantity);
        Assert.True(row2.IsActive);
        Assert.Equal(ImportApprovalStatus.Approved, row2.Status);
        Assert.Equal(sampleGuid, row2.ReferenceId);
        Assert.Equal("KEEP", row2.IgnoredProp);

        // Row 4 collected all 3 cell errors in one pass: D4 (fractional int 1.5), F4 (undefined enum 999), G4 (#DIV/0!)
        Assert.Equal(3, result.Errors.Count);
        Assert.Contains(result.Errors, e => e.RowNumber == 4 && e.CellAddress == "D4");
        Assert.Contains(result.Errors, e => e.RowNumber == 4 && e.CellAddress == "F4");
        Assert.Contains(result.Errors, e => e.RowNumber == 4 && e.CellAddress == "G4");
    }

    private sealed class HeaderlessPositionalRow
    {
        [ExcelColumn(ColumnIndex = 1)]
        public string Code { get; set; } = string.Empty;

        [ExcelColumn(ColumnIndex = 2)]
        public decimal Price { get; set; }
    }

    [Fact]
    public void Import_HeaderlessPositionalMapping_And_MaxRowsLimit_WorkAsConfigured()
    {
        byte[] workbook = BuildMinimalImportWorkbook(
            sheet1Xml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>10.5</v></c></row>
                    <row r="2"><c r="A2" t="s"><v>1</v></c><c r="B2"><v>20.25</v></c></row>
                  </sheetData>
                </worksheet>
                """,
            sharedStringsXml: """
                <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2">
                  <si><t>001</t></si>
                  <si><t>002</t></si>
                </sst>
                """);

        ImportResult<HeaderlessPositionalRow> ok = ExcelImporter.Read<HeaderlessPositionalRow>(
            workbook,
            new ExcelImportOptions { HeaderRow = 0, DataStartRow = 1 });

        Assert.True(ok.IsValid);
        Assert.Equal(2, ok.Rows.Count);
        Assert.Equal("001", ok.Rows[0].Code);
        Assert.Equal(10.5m, ok.Rows[0].Price);
        Assert.Equal("002", ok.Rows[1].Code);
        Assert.Equal(20.25m, ok.Rows[1].Price);

        Assert.Throws<InvalidDataException>(() =>
            ExcelImporter.Read<HeaderlessPositionalRow>(
                workbook,
                new ExcelImportOptions { HeaderRow = 0, DataStartRow = 1, MaxRows = 1 }));
    }

    private sealed class TimeAndUnmatchedDto
    {
        public string Code { get; set; } = string.Empty;

        public TimeOnly CheckInTime { get; set; }
    }

    [Fact]
    public void Import_RejectsGarbageIntegerForTimeOnly_And_DetectsZeroMatchingColumnsAsHeaderMismatch()
    {
        // 1. TimeOnly must reject plain integers like "999" (which TimeSpan.TryParse would treat as 999 days -> 00:00)
        byte[] badTimeWb = BuildMinimalImportWorkbook(
            sheet1Xml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>
                    <row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2" t="s"><v>3</v></c></row>
                    <row r="3"><c r="A3" t="s"><v>2</v></c><c r="B3"><v>0.375</v></c></row>
                  </sheetData>
                </worksheet>
                """,
            sharedStringsXml: """
                <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4">
                  <si><t>Code</t></si>
                  <si><t>CheckInTime</t></si>
                  <si><t>EMP-1</t></si>
                  <si><t>999</t></si>
                </sst>
                """);

        ImportResult<TimeAndUnmatchedDto> timeResult = ExcelImporter.Read<TimeAndUnmatchedDto>(badTimeWb);
        Assert.False(timeResult.IsValid);
        Assert.Single(timeResult.Rows);
        Assert.Equal(new TimeOnly(9, 0), timeResult.Rows[0].CheckInTime); // 0.375 day = 09:00
        Assert.Single(timeResult.Errors);
        Assert.Equal("B2", timeResult.Errors[0].CellAddress);
        Assert.Equal("999", timeResult.Errors[0].RawValue);

        // 2. Unrelated workbook with zero matching headers must report HeaderMismatch instead of returning empty objects
        byte[] unrelatedWb = BuildMinimalImportWorkbook(
            sheet1Xml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>
                    <row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2" t="s"><v>3</v></c></row>
                  </sheetData>
                </worksheet>
                """,
            sharedStringsXml: """
                <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4">
                  <si><t>UnrelatedColA</t></si>
                  <si><t>UnrelatedColB</t></si>
                  <si><t>foo</t></si>
                  <si><t>bar</t></si>
                </sst>
                """);

        ImportResult<TimeAndUnmatchedDto> mismatch = ExcelImporter.Read<TimeAndUnmatchedDto>(unrelatedWb);
        Assert.True(mismatch.HeaderMismatch);
        Assert.False(mismatch.IsValid);
        Assert.Empty(mismatch.Rows);
        Assert.Single(mismatch.Errors);
    }

    private static byte[] BuildMinimalImportWorkbook(string sheet1Xml, string sharedStringsXml)
    {
        using MemoryStream ms = new();
        using (ZipArchive zip = new(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteEntry(zip, "[Content_Types].xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
                  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
                </Types>
                """);

            WriteEntry(zip, "_rels/.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);

            WriteEntry(zip, "xl/workbook.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets>
                    <sheet name="Data" sheetId="1" r:id="rId1"/>
                  </sheets>
                </workbook>
                """);

            WriteEntry(zip, "xl/_rels/workbook.xml.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
                  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
                </Relationships>
                """);

            WriteEntry(zip, "xl/styles.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
                  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
                  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
                  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
                  <cellXfs count="2">
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyBorder="1"/>
                  </cellXfs>
                </styleSheet>
                """);

            WriteEntry(zip, "xl/sharedStrings.xml", sharedStringsXml);
            WriteEntry(zip, "xl/worksheets/sheet1.xml", sheet1Xml);
        }

        return ms.ToArray();
    }

    private static void WriteEntry(ZipArchive zip, string entryPath, string content)
    {
        ZipArchiveEntry entry = zip.CreateEntry(entryPath, CompressionLevel.Fastest);
        using StreamWriter writer = new(entry.Open(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        writer.Write(content.Trim());
    }
}
