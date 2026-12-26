using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Tests;

public sealed class TableRowRepeatingTests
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

    private sealed class PreviewViWordsFormatter : ITemplateFormatter
    {
        public string Name => "vi_words";

        public string Format(object? value, string? argument, CultureInfo culture) =>
            value is IConvertible conv
                ? string.Concat(conv.ToDecimal(CultureInfo.InvariantCulture).ToString("#,##0", CultureInfo.InvariantCulture), " đồng chẵn")
                : string.Empty;
    }

    [Fact]
    public void Render_InvoiceGoldenSample_WithFiveItems_ExpandsTableFormulasMergesAndPrintArea()
    {
        TemplateOptions options = new();
        options.RegisterFormatter(new PreviewViWordsFormatter());

        var items = new[]
        {
            new { Description = "Switch Core Layer-3 24-Port SFP+", Unit = "Bộ", Qty = 2, UnitPrice = 18_500_000m },
            new { Description = "Firewall Appliance HA Pair / 防火牆設備", Unit = "Cụm", Qty = 1, UnitPrice = 32_000_000m },
            new { Description = "Access Point Wi-Fi 7 Enterprise", Unit = "Cái", Qty = 6, UnitPrice = 4_250_000m },
            new { Description = "Cáp quang Single-Mode OS2 10G", Unit = "Cuộn", Qty = 3, UnitPrice = 1_800_000m },
            new { Description = "Dịch vụ cấu hình & nghiệm thu VLAN", Unit = "Gói", Qty = 1, UnitPrice = 8_600_000m }
        };

        decimal expectedTotal = items.Sum(i => i.Qty * i.UnitPrice); // 37,000,000 + 32,000,000 + 25,500,000 + 5,400,000 + 8,600,000 = 108,500,000

        var model = new
        {
            InvoiceNo = "INV-2026-0130",
            IssuedDate = new DateTime(2026, 12, 25),
            Customer = new
            {
                TaxCode = "0316889900",
                Name = "Công ty TNHH Công Nghệ Sao Khuê",
                Department = "Phòng Hạ Tầng IT / 資訊部",
                Address = "88 Lê Lợi, Quận 1, TP. Hồ Chí Minh"
            },
            Reason = "Thanh toán thiết bị nâng cấp mạng lõi Q4/2026",
            TotalAmount = expectedTotal,
            PreparedBy = "Nguyễn Văn An",
            CheckedBy = "Trần Thị Bình",
            ApprovedBy = "Lê Hoàng Nam",
            Items = items
        };

        string outPath = Path.Combine(GetRepoRoot(), "artifacts", "visual-check", "step1_3_invoice_full_table.xlsx");
        SheetTemplate.Render(GetGoldenPath("01_invoice_vat.xlsx"), model, options).ToExcel(outPath);

        XlsxPackage pkg = XlsxPackage.Load(outPath);
        Assert.False(pkg.HasPart("xl/calcChain.xml"));

        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        WorksheetDescriptor sheet = wb.GetWorksheet("Invoice");
        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(sheet);

        // 1. Verify 5 generated line rows (rows 10..14, delta = +4)
        for (int i = 0; i < items.Length; i++)
        {
            int row = 10 + i;
            ParsedCell idxCell = cells[new CellAddress(row, 1)];
            Assert.Equal(OpenXmlCellKind.Number, idxCell.Kind);
            Assert.Equal(i + 1, idxCell.NumericValue);

            Assert.Equal(items[i].Description, cells[new CellAddress(row, 2)].RawText);
            Assert.Equal(items[i].Unit, cells[new CellAddress(row, 3)].RawText);
            Assert.Equal((double)items[i].Qty, cells[new CellAddress(row, 4)].NumericValue);
            Assert.Equal((double)items[i].UnitPrice, cells[new CellAddress(row, 5)].NumericValue);

            ParsedCell lineFormula = cells[new CellAddress(row, 6)];
            Assert.Equal($"D{row}*E{row}", lineFormula.Formula);
        }

        // 2. Verify Total row shifted from row 11 -> row 15 and SUM expanded from F10:F10 -> F10:F14
        ParsedCell sumCell = cells[CellAddress.Parse("F15")];
        Assert.Equal("SUM(F10:F14)", sumCell.Formula);
        Assert.Equal("Tổng cộng / 合計 / Total", cells[CellAddress.Parse("A15")].RawText);

        // 3. Verify In-Words row shifted from 12 -> 16, and Signature names shifted from 16 -> 20
        Assert.Equal("Bằng chữ / 金額大寫 / In words: 108,500,000 đồng chẵn", cells[CellAddress.Parse("A16")].RawText);
        Assert.Equal("Nguyễn Văn An", cells[CellAddress.Parse("A20")].RawText);
        Assert.Equal("Trần Thị Bình", cells[CellAddress.Parse("C20")].RawText);
        Assert.Equal("Lê Hoàng Nam", cells[CellAddress.Parse("E20")].RawText);

        // 4. Verify <dimension ref="A1:F20"/> and shifted <mergeCells>
        XDocument sheetDoc = pkg.LoadPartXml(sheet.PartPath)!;
        XNamespace ns = OpenXmlNamespaces.Main;
        Assert.Equal("A1:F20", sheetDoc.Root!.Element(ns + "dimension")!.Attribute("ref")!.Value);

        HashSet<string> merges = sheetDoc.Root!
            .Element(ns + "mergeCells")!
            .Elements(ns + "mergeCell")
            .Select(m => m.Attribute("ref")!.Value)
            .ToHashSet(StringComparer.Ordinal);

        Assert.Contains("A15:E15", merges);
        Assert.Contains("A16:F16", merges);
        Assert.Contains("A18:B18", merges);
        Assert.Contains("E20:F20", merges);
        Assert.DoesNotContain("A11:E11", merges);

        // 5. Verify workbook.xml _xlnm.Print_Area expanded from Invoice!$A$1:$F$16 -> Invoice!$A$1:$F$20
        XDocument wbDoc = pkg.LoadPartXml(wb.WorkbookPartPath)!;
        XElement printArea = wbDoc.Root!
            .Element(ns + "definedNames")!
            .Elements(ns + "definedName")
            .Single(d => d.Attribute("name")?.Value == "_xlnm.Print_Area");
        Assert.Equal("Invoice!$A$1:$F$20", printArea.Value);

        // 6. Top-left logo in drawing1.xml stays anchored at 0-based rows 0..1
        XDocument drawingDoc = pkg.LoadPartXml("xl/drawings/drawing1.xml")!;
        XNamespace xdr = OpenXmlNamespaces.DrawingSpreadsheet;
        XElement anchor = drawingDoc.Root!.Element(xdr + "twoCellAnchor")!;
        Assert.Equal("0", anchor.Element(xdr + "from")!.Element(xdr + "row")!.Value);
        Assert.Equal("1", anchor.Element(xdr + "to")!.Element(xdr + "row")!.Value);
    }

    [Fact]
    public void Render_MultipageReportGoldenSample_With100Rows_ExpandsCountAndSumFormulasPreservingLeadingZeros()
    {
        string[] departments = ["Phòng Kỹ Thuật / 技術部", "Phòng Kế Toán / 會計部", "Phòng Nhân Sự / 人事部", "Phòng Sản Xuất / 製造部"];
        string[] names = ["Nguyễn Thị Hương / 阮氏香", "Trần Minh Quân / 陳明軍", "Lê Thu Thảo / 黎秋草", "Phạm Quốc Bảo / 范國寶"];

        var rows = Enumerable.Range(1, 100)
            .Select(idx => new
            {
                EmployeeId = idx.ToString("00000", CultureInfo.InvariantCulture), // "00001" .. "00100"
                FullName = names[(idx - 1) % names.Length],
                Department = departments[(idx - 1) % departments.Length],
                WorkDate = new DateTime(2026, 12, ((idx - 1) % 28) + 1),
                Note = $"Ca chuẩn đợt {(idx - 1) / 25 + 1} / 第{(idx - 1) / 25 + 1}梯次",
                Amount = 150_000m + (idx * 10_000m)
            })
            .ToList();

        var reportModel = new
        {
            PrintDate = new DateTime(2026, 12, 25, 15, 10, 0),
            PrintBy = "Quy Doan",
            Items = rows
        };

        string outPath = Path.Combine(GetRepoRoot(), "artifacts", "visual-check", "step1_3_report_100_rows.xlsx");
        SheetTemplate.Render(GetGoldenPath("02_report_multipage.xlsx"), reportModel)
            .SetCell("B2", "HQ-01")
            .ReplaceText("YYYY/MM", "2026/12")
            .ToExcel(outPath);

        XlsxPackage pkg = XlsxPackage.Load(outPath);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        WorksheetDescriptor sheet = wb.GetWorksheet("Report");
        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(sheet);

        // First & 100th generated rows (rows 7..106, delta = +99)
        Assert.Equal("00001", cells[CellAddress.Parse("A7")].RawText);
        Assert.Equal(OpenXmlCellKind.Text, cells[CellAddress.Parse("A7")].Kind);
        Assert.Equal(OpenXmlCellKind.DateTime, cells[CellAddress.Parse("D7")].Kind);
        Assert.Equal(160_000d, cells[CellAddress.Parse("F7")].NumericValue);

        Assert.Equal("00100", cells[CellAddress.Parse("A106")].RawText);
        Assert.Equal(1_150_000d, cells[CellAddress.Parse("F106")].NumericValue);

        // Summary row shifted from row 8 -> row 107
        Assert.Equal("COUNT(F7:F106)", cells[CellAddress.Parse("D107")].Formula);
        Assert.Equal("SUM(F7:F106)", cells[CellAddress.Parse("F107")].Formula);

        XDocument sheetDoc = pkg.LoadPartXml(sheet.PartPath)!;
        XNamespace ns = OpenXmlNamespaces.Main;
        Assert.Equal("A1:F107", sheetDoc.Root!.Element(ns + "dimension")!.Attribute("ref")!.Value);

        // Print_Titles above row 7 remains Report!$6:$6
        XDocument wbDoc = pkg.LoadPartXml(wb.WorkbookPartPath)!;
        XElement printTitles = wbDoc.Root!
            .Element(ns + "definedNames")!
            .Elements(ns + "definedName")
            .Single(d => d.Attribute("name")?.Value == "_xlnm.Print_Titles");
        Assert.Equal("Report!$6:$6", printTitles.Value);
    }

    [Fact]
    public void EmptyCollection_KeepBlankRow_ClearsPlaceholdersAndIntraRowFormulaWhilePreservingAggregateRefs()
    {
        TemplateOptions options = new()
        {
            EmptyCollectionBehavior = EmptyCollectionBehavior.KeepBlankRow
        };
        options.RegisterFormatter(new PreviewViWordsFormatter());

        var emptyModel = new
        {
            InvoiceNo = "INV-EMPTY-01",
            IssuedDate = new DateTime(2026, 12, 25),
            Customer = new { TaxCode = "0300", Name = "Khách Lẻ", Department = "N/A", Address = "HCM" },
            Reason = "Kiểm tra bảng rỗng KeepBlankRow",
            TotalAmount = 0m,
            PreparedBy = "An",
            CheckedBy = "Bình",
            ApprovedBy = "Nam",
            Items = Array.Empty<object>()
        };

        byte[] rendered = SheetTemplate.Render(GetGoldenPath("01_invoice_vat.xlsx"), emptyModel, options).ToExcelBytes();
        XlsxPackage pkg = XlsxPackage.Load(rendered);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(wb.Worksheets[0]);

        // Row 10 kept with styled empty cells (no dangling placeholder or #DIV/0! formula)
        Assert.Equal(OpenXmlCellKind.Empty, cells[CellAddress.Parse("A10")].Kind);
        Assert.Equal(OpenXmlCellKind.Empty, cells[CellAddress.Parse("B10")].Kind);
        Assert.Equal(OpenXmlCellKind.Empty, cells[CellAddress.Parse("F10")].Kind);
        Assert.True(cells[CellAddress.Parse("A10")].StyleIndex > 0);

        // Row 11 remains at row 11 with valid SUM(F10:F10)
        Assert.Equal("SUM(F10:F10)", cells[CellAddress.Parse("F11")].Formula);
    }

    [Fact]
    public void EmptyCollection_RemoveRow_DeletesTemplateRowRewritesAggregatesToZeroAndShiftsUpByOne()
    {
        TemplateOptions options = new()
        {
            EmptyCollectionBehavior = EmptyCollectionBehavior.RemoveRow
        };
        options.RegisterFormatter(new PreviewViWordsFormatter());

        var emptyModel = new
        {
            InvoiceNo = "INV-EMPTY-02",
            IssuedDate = new DateTime(2026, 12, 25),
            Customer = new { TaxCode = "0300", Name = "Khách Lẻ", Department = "N/A", Address = "HCM" },
            Reason = "Kiểm tra bảng rỗng RemoveRow",
            TotalAmount = 0m,
            PreparedBy = "An",
            CheckedBy = "Bình",
            ApprovedBy = "Nam",
            Items = Array.Empty<object>()
        };

        byte[] rendered = SheetTemplate.Render(GetGoldenPath("01_invoice_vat.xlsx"), emptyModel, options).ToExcelBytes();
        XlsxPackage pkg = XlsxPackage.Load(rendered);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        WorksheetDescriptor sheet = wb.Worksheets[0];
        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(sheet);

        // Old row 11 (Total) shifted up to row 10, and SUM(F10:F10) rewritten safely to 0 (no #REF!)
        Assert.Equal("Tổng cộng / 合計 / Total", cells[CellAddress.Parse("A10")].RawText);
        Assert.Equal("0", cells[CellAddress.Parse("F10")].Formula);
        Assert.Equal("Nam", cells[CellAddress.Parse("E15")].RawText);

        XDocument wbDoc = pkg.LoadPartXml(wb.WorkbookPartPath)!;
        XNamespace ns = OpenXmlNamespaces.Main;
        XElement printArea = wbDoc.Root!.Element(ns + "definedNames")!.Element(ns + "definedName")!;
        Assert.Equal("Invoice!$A$1:$F$15", printArea.Value);
    }

    private sealed class NullCollectionInvoiceDto
    {
        public NestedCustomerDto? Customer { get; init; }

        public List<LineDto>? Items { get; init; }
    }

    private sealed class NestedCustomerDto
    {
        public string? Name { get; init; }
    }

    private sealed class LineDto
    {
        public string? Name { get; init; }
    }

    [Fact]
    public void NullPocoCollectionProperty_IsTreatedAsZeroItemRepeatingTable_WhileNullScalarObjectClearsCleanly()
    {
        byte[] template = BuildWorkbookWithDrawingAndTwoSheets(
            sharedStringsXml: """
                <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2">
                  <si><t>{{Customer.Name}}</t></si>
                  <si><t>{{Items.Name}}</t></si>
                </sst>
                """,
            sheet1Xml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1"><c r="A1" t="s"><v>0</v></c></row>
                    <row r="2"><c r="A2" s="1" t="s"><v>1</v></c></row>
                    <row r="3"><c r="A3"><f>COUNTA(A2:A2)</f></c></row>
                  </sheetData>
                </worksheet>
                """);

        NullCollectionInvoiceDto dto = new() { Customer = null, Items = null };

        byte[] output = SheetTemplate.Render(
            template,
            dto,
            new TemplateOptions { EmptyCollectionBehavior = EmptyCollectionBehavior.RemoveRow }).ToExcelBytes();

        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(output));
        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(wb.Worksheets[0]);

        Assert.Equal(OpenXmlCellKind.Empty, cells[CellAddress.Parse("A1")].Kind);
        Assert.Equal("0", cells[CellAddress.Parse("A2")].Formula);
    }

    [Fact]
    public void MultipleTables_IntraRowMerges_PinnedFormulas_CrossSheetRefs_And_DrawingStampAnchors_ShiftAccurately()
    {
        CultureInfo prevCulture = CultureInfo.CurrentCulture;
        try
        {
            // Stress-test under comma-decimal vi-VN locale
            CultureInfo.CurrentCulture = new CultureInfo("vi-VN");

            byte[] template = BuildWorkbookWithDrawingAndTwoSheets(
                sharedStringsXml: """
                    <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4">
                      <si><t>{{Hardware.Title}}</t></si>
                      <si><t>{{Hardware.Cost}}</t></si>
                      <si><t>{{Services.Title}}</t></si>
                      <si><t>{{Services.Fee}}</t></si>
                    </sst>
                    """,
                sheet1Xml: """
                    <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                               xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                      <dimension ref="A1:D10"/>
                      <sheetData>
                        <row r="2"><c r="B2"><v>0.1</v></c></row>
                        <row r="4">
                          <c r="A4" t="s"><v>0</v></c>
                          <c r="B4"/>
                          <c r="C4" t="s"><v>1</v></c>
                          <c r="D4"><f>IF(LOG10(C4)&gt;0, C4*(1+$B$2)+Rates!B12, "Ref C4")</f></c>
                        </row>
                        <row r="5"><c r="D5"><f>SUM(D4:D4)</f></c></row>
                        <row r="7">
                          <c r="A7" t="s"><v>2</v></c>
                          <c r="B7"/>
                          <c r="C7" t="s"><v>3</v></c>
                          <c r="D7"><f>C7/$D$8</f></c>
                        </row>
                        <row r="8"><c r="D8"><f>SUM(C7:C7)</f></c></row>
                        <row r="10"><c r="D10"><f>$D$5+SUM(C7:C7)</f></c></row>
                      </sheetData>
                      <mergeCells count="2">
                        <mergeCell ref="A4:B4"/>
                        <mergeCell ref="A7:B7"/>
                      </mergeCells>
                      <drawing r:id="rId1"/>
                    </worksheet>
                    """,
                sheet2Xml: """
                    <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                      <sheetData>
                        <row r="1"><c r="A1"><f>SUM(Quote!D4:D4)</f></c></row>
                        <row r="12"><c r="B12"><v>50</v></c></row>
                      </sheetData>
                    </worksheet>
                    """,
                drawing1Xml: """
                    <xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">
                      <xdr:twoCellAnchor editAs="oneCell">
                        <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                        <xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
                      </xdr:twoCellAnchor>
                      <xdr:twoCellAnchor editAs="oneCell">
                        <xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                        <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
                      </xdr:twoCellAnchor>
                    </xdr:wsDr>
                    """);

            var model = new
            {
                Hardware = new[]
                {
                    new { Title = "Router", Cost = 1000m },
                    new { Title = "Switch", Cost = 2000m },
                    new { Title = "UPS", Cost = 500m }
                }, // 3 rows -> delta1 = +2 (rows 4..6; old row 5 -> 7; old row 7 -> 9; old row 8 -> 10; old row 10 -> 12)
                Services = new[]
                {
                    new { Title = "Install", Fee = 300m },
                    new { Title = "Training", Fee = 700m }
                } // 2 rows at row 9 -> delta2 = +1 (rows 9..10; old row 10 -> 11; old row 12 -> 13; total delta = +3)
            };

            byte[] output = SheetTemplate.Render(template, model).ToExcelBytes();
            XlsxPackage pkg = XlsxPackage.Load(output);
            WorkbookStructure wb = WorkbookStructure.Load(pkg);

            WorksheetDescriptor quoteSheet = wb.GetWorksheet("Quote");
            Dictionary<CellAddress, ParsedCell> quoteCells = wb.ReadWorksheetCells(quoteSheet);

            // Table 1 (rows 4..6): LOG10(C4), $B$2 pinned, Rates!B12 untouched, "Ref C4" string literal untouched
            Assert.Equal("IF(LOG10(C4)>0, C4*(1+$B$2)+Rates!B12, \"Ref C4\")", quoteCells[CellAddress.Parse("D4")].Formula);
            Assert.Equal("IF(LOG10(C6)>0, C6*(1+$B$2)+Rates!B12, \"Ref C4\")", quoteCells[CellAddress.Parse("D6")].Formula);
            Assert.Equal("SUM(D4:D6)", quoteCells[CellAddress.Parse("D7")].Formula);

            // Table 2 (shifted from row 7 -> rows 9..10): denominator $D$8 shifted to $D$11!
            Assert.Equal("C9/$D$11", quoteCells[CellAddress.Parse("D9")].Formula);
            Assert.Equal("C10/$D$11", quoteCells[CellAddress.Parse("D10")].Formula);
            Assert.Equal("SUM(C9:C10)", quoteCells[CellAddress.Parse("D11")].Formula);

            // Grand Total (old row 10 -> row 13): $D$5 shifted to $D$7, SUM(C7:C7) shifted & expanded to SUM(C9:C10)
            Assert.Equal("$D$7+SUM(C9:C10)", quoteCells[CellAddress.Parse("D13")].Formula);

            // Intra-row merges duplicated for all 3 Hardware rows + 2 Services rows = 5 merges
            XDocument quoteDoc = pkg.LoadPartXml(quoteSheet.PartPath)!;
            XNamespace ns = OpenXmlNamespaces.Main;
            HashSet<string> merges = quoteDoc.Root!
                .Element(ns + "mergeCells")!
                .Elements(ns + "mergeCell")
                .Select(m => m.Attribute("ref")!.Value)
                .ToHashSet(StringComparer.Ordinal);

            Assert.Equal(5, merges.Count);
            Assert.Contains("A4:B4", merges);
            Assert.Contains("A5:B5", merges);
            Assert.Contains("A6:B6", merges);
            Assert.Contains("A9:B9", merges);
            Assert.Contains("A10:B10", merges);

            // Drawing anchors: top anchor (0..1) untouched; bottom stamp anchor (0-based 8..9 = 1-based rows 9..10) shifted by +3 -> (11..12)
            XDocument drawingDoc = pkg.LoadPartXml("xl/drawings/drawing1.xml")!;
            XNamespace xdr = OpenXmlNamespaces.DrawingSpreadsheet;
            List<XElement> anchors = drawingDoc.Root!.Elements(xdr + "twoCellAnchor").ToList();
            Assert.Equal("0", anchors[0].Element(xdr + "from")!.Element(xdr + "row")!.Value);
            Assert.Equal("11", anchors[1].Element(xdr + "from")!.Element(xdr + "row")!.Value);
            Assert.Equal("12", anchors[1].Element(xdr + "to")!.Element(xdr + "row")!.Value);

            // Cross-sheet formula on sheet "Rates" A1 (=SUM(Quote!D4:D4)) expanded to =SUM(Quote!D4:D6)
            Dictionary<CellAddress, ParsedCell> ratesCells = wb.ReadWorksheetCells(wb.GetWorksheet("Rates"));
            Assert.Equal("SUM(Quote!D4:D6)", ratesCells[CellAddress.Parse("A1")].Formula);
        }
        finally
        {
            CultureInfo.CurrentCulture = prevCulture;
        }
    }

    [Fact]
    public void RunningBalanceFormula_AutoFilter_ConditionalFormatting_DataValidations_And_ConcurrentRenders_RemainExact()
    {
        byte[] template = BuildWorkbookWithDrawingAndTwoSheets(
            sharedStringsXml: """
                <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
                  <si><t>{{Items.Amount}}</t></si>
                </sst>
                """,
            sheet1Xml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:B6"/>
                  <sheetData>
                    <row r="1"><c r="A1"/><c r="B1"/></row>
                    <row r="2">
                      <c r="A2" t="s"><v>0</v></c>
                      <c r="B2"><f>SUM($A$2:A2)</f></c>
                    </row>
                    <row r="6"><c r="A6"/></row>
                  </sheetData>
                  <autoFilter ref="A1:B2"/>
                  <conditionalFormatting sqref="A2:A2 B2:B2">
                    <cfRule type="cellIs" priority="1" operator="lessThan"><formula>0</formula></cfRule>
                  </conditionalFormatting>
                  <dataValidations count="1">
                    <dataValidation type="decimal" sqref="A2:A2"/>
                  </dataValidations>
                  <hyperlinks>
                    <hyperlink ref="A6" location="Quote!A1"/>
                  </hyperlinks>
                </worksheet>
                """);

        CompiledSheetTemplate compiled = SheetTemplate.Compile(template);

        // Concurrent thread-safety check across 32 parallel renders with varying row counts (0..15)
        Parallel.For(0, 32, workerId =>
        {
            int count = workerId % 16;
            var list = Enumerable.Range(1, count).Select(n => new { Amount = n * 100m }).ToList();
            byte[] bytes = compiled.Render(new { Items = list }).ToExcelBytes();

            XlsxPackage pkg = XlsxPackage.Load(bytes);
            WorkbookStructure wb = WorkbookStructure.Load(pkg);
            WorksheetDescriptor sheet = wb.GetWorksheet("Quote");
            Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(sheet);

            if (count == 0)
            {
                Assert.Equal(OpenXmlCellKind.Empty, cells[CellAddress.Parse("A2")].Kind);
                Assert.Equal(OpenXmlCellKind.Empty, cells[CellAddress.Parse("B2")].Kind);
            }
            else
            {
                int lastRow = 2 + count - 1;
                int delta = count - 1;
                Assert.Equal($"SUM($A$2:A{lastRow})", cells[new CellAddress(lastRow, 2)].Formula);

                XDocument doc = pkg.LoadPartXml(sheet.PartPath)!;
                XNamespace ns = OpenXmlNamespaces.Main;
                Assert.Equal($"A1:B{lastRow}", doc.Root!.Element(ns + "autoFilter")!.Attribute("ref")!.Value);

                if (count > 1)
                {
                    Assert.Equal($"A2:A{lastRow} B2:B{lastRow}", doc.Root!.Element(ns + "conditionalFormatting")!.Attribute("sqref")!.Value);
                    Assert.Equal($"A2:A{lastRow}", doc.Root!.Element(ns + "dataValidations")!.Element(ns + "dataValidation")!.Attribute("sqref")!.Value);
                    Assert.Equal($"A{6 + delta}", doc.Root!.Element(ns + "hyperlinks")!.Element(ns + "hyperlink")!.Attribute("ref")!.Value);
                }
            }
        });
    }

    [Fact]
    public void SharedFormulas_PinnedIntraRowTableRanges_TemplateInjectionImmunity_And_HyperlinkRelsCleanup_WorkCleanly()
    {
        byte[] template = BuildWorkbookWithDrawingAndTwoSheets(
            sharedStringsXml: """
                <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="3">
                  <si><t>{{Items.Label}}</t></si>
                  <si><t>{{Items.Q1}}</t></si>
                  <si><t>{{Items.Q2}}</t></si>
                </sst>
                """,
            sheet1Xml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <dimension ref="A1:E3"/>
                  <sheetData>
                    <row r="2">
                      <c r="A2" t="s"><v>0</v></c>
                      <c r="B2" t="s"><v>1</v></c>
                      <c r="C2" t="s"><v>2</v></c>
                      <c r="D2"><f>B2+C2</f></c>
                      <c r="E2"><f>D2/SUM($D$2:$D$2)</f></c>
                    </row>
                    <row r="3">
                      <c r="B3"><f t="shared" ref="B3:D3" si="0">SUM(B2:B2)</f><v>0</v></c>
                      <c r="C3"><f t="shared" si="0"/><v>0</v></c>
                      <c r="D3"><f t="shared" si="0"/><v>0</v></c>
                    </row>
                  </sheetData>
                </worksheet>
                """);

        var model = new
        {
            SecretToken = "MUST_NOT_LEAK",
            Items = new[]
            {
                new { Label = "Row with {{SecretToken}} & {{Unresolved}}", Q1 = 100m, Q2 = 50m },
                new { Label = "Second &=SecretToken", Q1 = 200m, Q2 = 150m },
                new { Label = "Third", Q1 = 300m, Q2 = 200m }
            }
        };

        // Strict mode (MissingPropertyBehavior.Throw + AllowSmartMarkers = true) must NOT re-parse bound item data!
        TemplateOptions strictOptions = new()
        {
            AllowSmartMarkers = true,
            MissingPropertyBehavior = MissingPropertyBehavior.Throw
        };

        string outPath = Path.Combine(GetRepoRoot(), "artifacts", "visual-check", "step1_3_shared_formula_audit.xlsx");
        SheetTemplate.Render(template, model, strictOptions).ToExcel(outPath);

        XlsxPackage pkg = XlsxPackage.Load(outPath);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        WorksheetDescriptor sheet = wb.GetWorksheet("Quote");
        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(sheet);

        // 1. User database strings containing {{...}} or &=... preserved verbatim (zero second-pass template injection)
        Assert.Equal("Row with {{SecretToken}} & {{Unresolved}}", cells[CellAddress.Parse("A2")].RawText);
        Assert.Equal("Second &=SecretToken", cells[CellAddress.Parse("A3")].RawText);

        // 2. Full-table $-pinned range inside intra-row formula expanded on ALL rows (including first row k=0!)
        Assert.Equal("D2/SUM($D$2:$D$4)", cells[CellAddress.Parse("E2")].Formula);
        Assert.Equal("D3/SUM($D$2:$D$4)", cells[CellAddress.Parse("E3")].Formula);
        Assert.Equal("D4/SUM($D$2:$D$4)", cells[CellAddress.Parse("E4")].Formula);

        // 3. Downstream shared formulas (<f t="shared" ref="B3:D3" si="0"> + empty followers) materialized & expanded cleanly
        Assert.Equal("SUM(B2:B4)", cells[CellAddress.Parse("B5")].Formula);
        Assert.Equal("SUM(C2:C4)", cells[CellAddress.Parse("C5")].Formula);
        Assert.Equal("SUM(D2:D4)", cells[CellAddress.Parse("D5")].Formula);

        XDocument sheetDoc = pkg.LoadPartXml(sheet.PartPath)!;
        XNamespace ns = OpenXmlNamespaces.Main;
        Assert.All(sheetDoc.Descendants(ns + "f"), f =>
        {
            Assert.Null(f.Attribute("t"));
            Assert.Null(f.Attribute("ref"));
            Assert.Null(f.Attribute("si"));
        });
    }

    private static byte[] BuildWorkbookWithDrawingAndTwoSheets(
        string sharedStringsXml,
        string sheet1Xml,
        string? sheet2Xml = null,
        string? drawing1Xml = null)
    {
        using MemoryStream ms = new();
        using (ZipArchive zip = new(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            bool hasSheet2 = !string.IsNullOrEmpty(sheet2Xml);
            bool hasDrawing = !string.IsNullOrEmpty(drawing1Xml);

            WriteEntry(zip, "[Content_Types].xml", $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                  {(hasSheet2 ? "<Override PartName=\"/xl/worksheets/sheet2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" : string.Empty)}
                  {(hasDrawing ? "<Override PartName=\"/xl/drawings/drawing1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>" : string.Empty)}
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

            WriteEntry(zip, "xl/workbook.xml", $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets>
                    <sheet name="Quote" sheetId="1" r:id="rId1"/>
                    {(hasSheet2 ? "<sheet name=\"Rates\" sheetId=\"2\" r:id=\"rId4\"/>" : string.Empty)}
                  </sheets>
                </workbook>
                """);

            WriteEntry(zip, "xl/_rels/workbook.xml.rels", $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
                  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
                  {(hasSheet2 ? "<Relationship Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet2.xml\"/>" : string.Empty)}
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

            if (hasSheet2)
            {
                WriteEntry(zip, "xl/worksheets/sheet2.xml", sheet2Xml!);
            }

            if (hasDrawing)
            {
                WriteEntry(zip, "xl/worksheets/_rels/sheet1.xml.rels", """
                    <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
                    </Relationships>
                    """);
                WriteEntry(zip, "xl/drawings/drawing1.xml", drawing1Xml!);
            }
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
