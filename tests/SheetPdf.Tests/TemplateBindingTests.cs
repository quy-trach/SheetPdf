using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Tests;

public sealed class TemplateBindingTests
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
    public void Render_InvoiceGoldenSample_PopulatesSingleFieldsPreservesRichTextBoldAndNativeDate()
    {
        TemplateOptions options = new();
        options.RegisterFormatter(new PreviewViWordsFormatter());

        var model = new
        {
            InvoiceNo = "INV-2026-0089",
            IssuedDate = new DateTime(2026, 12, 25),
            Customer = new
            {
                TaxCode = "0312345678",
                Name = "Công ty TNHH Minh Phát",
                Department = "Phòng Kế Toán / 會計部",
                Address = "128 Nguyễn Huệ, Quận 1, TP. Hồ Chí Minh"
            },
            Reason = "Thanh toán chi phí thiết bị hạ tầng mạng quý 4/2026",
            TotalAmount = 48_500_000m,
            PreparedBy = "Nguyễn Văn An",
            CheckedBy = "Trần Thị Bình",
            ApprovedBy = "Lê Hoàng Nam",
            Items = new[]
            {
                new { Description = "Switch Core 24-Port", Unit = "Bộ", Qty = 2, UnitPrice = 24_250_000m }
            }
        };

        string outPath = Path.Combine(GetRepoRoot(), "artifacts", "visual-check", "step1_2_invoice_single_fields.xlsx");

        CompiledSheetTemplate compiled = SheetTemplate.Compile(GetGoldenPath("01_invoice_vat.xlsx"), options);
        compiled.Render(model).ToExcel(outPath);

        XlsxPackage pkg = XlsxPackage.Load(outPath);
        Assert.False(pkg.HasPart("xl/calcChain.xml"));

        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(wb.Worksheets[0]);

        // Mixed text + date formatter with dd/MM/yyyy
        Assert.Equal(
            "Số / 編號 / No.: INV-2026-0089   —   Ngày / 日期 / Date: 25/12/2026",
            cells[CellAddress.Parse("B2")].RawText);

        // Leading-zero tax code preserved as exact string
        Assert.Equal("0312345678", cells[CellAddress.Parse("B4")].RawText);
        Assert.Equal(OpenXmlCellKind.Text, cells[CellAddress.Parse("B4")].Kind);

        // Pure single-placeholder {{IssuedDate}} at E4 written as native Excel OADate serial keeping style s="6"
        ParsedCell e4 = cells[CellAddress.Parse("E4")];
        Assert.Equal(OpenXmlCellKind.DateTime, e4.Kind);
        Assert.Equal(new DateTime(2026, 12, 25), e4.DateTimeValue);

        // Rich-text cell A5 keeps 3 runs, with Customer.Name bolded in the middle run
        ParsedCell a5 = cells[CellAddress.Parse("A5")];
        Assert.Equal(
            "Kính gửi / 致: Công ty TNHH Minh Phát — Bộ phận / 部門: Phòng Kế Toán / 會計部",
            a5.RawText);
        Assert.NotNull(a5.SharedStringIndex);
        SharedStringItem richA5 = wb.SharedStrings[a5.SharedStringIndex.Value];
        Assert.True(richA5.IsRichText);
        Assert.Equal(3, richA5.Runs.Count);
        Assert.Equal("Công ty TNHH Minh Phát", richA5.Runs[1].Text);
        Assert.NotNull(richA5.Runs[1].RunProperties?.Element(OpenXmlNamespaces.Main + "b"));
        Assert.Null(richA5.Runs[0].RunProperties?.Element(OpenXmlNamespaces.Main + "b"));

        // Custom formatter & signatures
        Assert.Equal("Bằng chữ / 金額大寫 / In words: 48,500,000 đồng chẵn", cells[CellAddress.Parse("A12")].RawText);
        Assert.Equal("Nguyễn Văn An", cells[CellAddress.Parse("A16")].RawText);
        Assert.Equal("Trần Thị Bình", cells[CellAddress.Parse("C16")].RawText);
        Assert.Equal("Lê Hoàng Nam", cells[CellAddress.Parse("E16")].RawText);

        // Repeating table row (1 item -> delta = 0) populated with native 1-based index and item text
        Assert.Equal(OpenXmlCellKind.Number, cells[CellAddress.Parse("A10")].Kind);
        Assert.Equal(1d, cells[CellAddress.Parse("A10")].NumericValue);
        Assert.Equal("Switch Core 24-Port", cells[CellAddress.Parse("B10")].RawText);
    }

    [Fact]
    public void Render_MultipageReportGoldenSample_AppliesHybridSetCellReplaceTextAndColonTimeFormat()
    {
        Dictionary<string, object?> dictModel = new()
        {
            ["PrintDate"] = new DateTime(2026, 12, 25, 14, 35, 0),
            ["PrintBy"] = "Quy Doan",
            ["Items"] = new List<Dictionary<string, object?>>()
        };

        string outPath = Path.Combine(GetRepoRoot(), "artifacts", "visual-check", "step1_2_report_header.xlsx");

        SheetTemplate.Render(GetGoldenPath("02_report_multipage.xlsx"), dictModel)
            .SetCell("B2", "HQ-01")
            .ReplaceText("YYYY/MM", "2026/12")
            .ToExcel(outPath);

        XlsxPackage pkg = XlsxPackage.Load(outPath);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(wb.GetWorksheet("Report"));

        Assert.Equal("HQ-01", cells[CellAddress.Parse("B2")].RawText);
        Assert.Equal("2026/12", cells[CellAddress.Parse("D2")].RawText);
        Assert.Equal("2026/12/25 14:35", cells[CellAddress.Parse("F2")].RawText);
        Assert.Equal("Quy Doan", cells[CellAddress.Parse("B3")].RawText);
    }

    [Fact]
    public void CrossRunRichText_ReconstructsPlaceholderSplitMidTokenAcrossFourRuns_AndStripsPhoneticTags()
    {
        byte[] templateBytes = BuildMinimalWorkbook(
            sharedStringsXml: """
                <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
                  <si>
                    <r><t xml:space="preserve">Dear {</t></r>
                    <r><rPr><b/><color rgb="FFFF0000"/></rPr><t>{Cust</t></r>
                    <r><rPr><i/><color rgb="FF0000FF"/></rPr><t>omer.</t></r>
                    <r><t>Name}}, welcome!</t></r>
                    <rPh sb="0" eb="4"><t>PHONETIC_NOISE</t></rPh>
                    <phoneticPr fontId="0" type="noConversion"/>
                  </si>
                </sst>
                """,
            sheet1Xml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1"><c r="A1" t="s"><v>0</v></c></row>
                  </sheetData>
                </worksheet>
                """);

        byte[] rendered = SheetTemplate.Render(templateBytes, new { Customer = new { Name = "Minh Phát" } })
            .ToExcelBytes();

        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(rendered));
        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(wb.Worksheets[0]);

        ParsedCell a1 = cells[CellAddress.Parse("A1")];
        Assert.Equal("Dear Minh Phát, welcome!", a1.RawText);
        Assert.DoesNotContain("PHONETIC_NOISE", a1.RawText, StringComparison.Ordinal);

        SharedStringItem rich = wb.SharedStrings[a1.SharedStringIndex!.Value];
        Assert.True(rich.IsRichText);
        Assert.Equal(3, rich.Runs.Count);
        Assert.Equal("Dear ", rich.Runs[0].Text);
        Assert.Equal("Minh Phát", rich.Runs[1].Text);
        Assert.Equal(", welcome!", rich.Runs[2].Text);

        // Replacement inherits style of the first identifier character 'C' (Run 1: Bold + Red FFFF0000)
        Assert.NotNull(rich.Runs[1].RunProperties?.Element(OpenXmlNamespaces.Main + "b"));
        Assert.Equal(
            "FFFF0000",
            rich.Runs[1].RunProperties?.Element(OpenXmlNamespaces.Main + "color")?.Attribute("rgb")?.Value);
    }

    [Fact]
    public void NativeTypes_And_SmartMarkers_WorkCleanlyUnderVietnameseCommaLocale()
    {
        CultureInfo prev = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = new CultureInfo("vi-VN");

            byte[] templateBytes = BuildMinimalWorkbook(
                sharedStringsXml: """
                    <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="5" uniqueCount="5">
                      <si><t>&amp;=Company.Title</t></si>
                      <si><t>&amp;=$NetAmount(numeric)</t></si>
                      <si><t>{{IsApproved}}</t></si>
                      <si><t>{{OptionalNote}}</t></si>
                      <si><t>{{EffectiveDate}}</t></si>
                    </sst>
                    """,
                sheet1Xml: """
                    <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                      <dimension ref="A1:E1"/>
                      <sheetData>
                        <row r="1">
                          <c r="A1" s="1" t="s"><v>0</v></c>
                          <c r="B1" s="1" t="s"><v>1</v></c>
                          <c r="C1" s="1" t="s"><v>2</v></c>
                          <c r="D1" s="1" t="s"><v>3</v></c>
                          <c r="E1" t="s"><v>4</v></c>
                        </row>
                      </sheetData>
                    </worksheet>
                    """);

            var data = new
            {
                Company = new { Title = "Sao Việt Corp" },
                NetAmount = 1234567.89m,
                IsApproved = true,
                OptionalNote = (string?)null,
                EffectiveDate = new DateOnly(2026, 12, 31)
            };

            byte[] output = SheetTemplate.Render(templateBytes, data, new TemplateOptions { AllowSmartMarkers = true })
                .SetCell("B3", 99.5d) // Inserts out-of-bounds cell & expands <dimension>
                .ToExcelBytes();

            XlsxPackage pkg = XlsxPackage.Load(output);
            WorkbookStructure wb = WorkbookStructure.Load(pkg);
            Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(wb.Worksheets[0]);

            Assert.Equal("Sao Việt Corp", cells[CellAddress.Parse("A1")].RawText);

            ParsedCell b1 = cells[CellAddress.Parse("B1")];
            Assert.Equal(OpenXmlCellKind.Number, b1.Kind);
            Assert.Equal(1234567.89d, b1.NumericValue!.Value, precision: 2);
            Assert.Equal(1, b1.StyleIndex); // Preserved original style index s="1"

            ParsedCell c1 = cells[CellAddress.Parse("C1")];
            Assert.Equal(OpenXmlCellKind.Boolean, c1.Kind);
            Assert.True(c1.BooleanValue);

            ParsedCell d1 = cells[CellAddress.Parse("D1")];
            Assert.Equal(OpenXmlCellKind.Empty, d1.Kind);
            Assert.Equal(1, d1.StyleIndex); // Border/fill style preserved even when null

            // Unstyled DateOnly cell E1 received automatic built-in Short Date (numFmtId=14) style
            ParsedCell e1 = cells[CellAddress.Parse("E1")];
            Assert.Equal(OpenXmlCellKind.DateTime, e1.Kind);
            Assert.Equal(new DateTime(2026, 12, 31), e1.DateTimeValue);

            // SetCell expanded <dimension> to A1:E3 and wrote invariant decimal 99.5
            Assert.Equal(99.5d, cells[CellAddress.Parse("B3")].NumericValue);
            XDocument sheetXml = pkg.LoadPartXml("xl/worksheets/sheet1.xml")!;
            Assert.Equal("A1:E3", sheetXml.Root!.Element(OpenXmlNamespaces.Main + "dimension")!.Attribute("ref")!.Value);
        }
        finally
        {
            CultureInfo.CurrentCulture = prev;
        }
    }

    [Fact]
    public void MultiSheet_SharedStringIsolation_DoesNotMutateOtherSheetsSharingSameStringIndex()
    {
        using MemoryStream ms = new();
        using (ZipArchive zip = new(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteXmlEntry(zip, "[Content_Types].xml",
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>");
            WriteXmlEntry(zip, "_rels/.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);
            WriteXmlEntry(zip, "xl/workbook.xml", """
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets>
                    <sheet name="First" sheetId="1" r:id="rId1"/>
                    <sheet name="Second" sheetId="2" r:id="rId2"/>
                  </sheets>
                </workbook>
                """);
            WriteXmlEntry(zip, "xl/_rels/workbook.xml.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
                  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
                </Relationships>
                """);
            WriteXmlEntry(zip, "xl/sharedStrings.xml", """
                <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="1">
                  <si><t>SHARED_TOKEN</t></si>
                </sst>
                """);
            WriteXmlEntry(zip, "xl/worksheets/sheet1.xml", """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="s"><v>0</v></c></row>
                  </sheetData>
                </worksheet>
                """);
            WriteXmlEntry(zip, "xl/worksheets/sheet2.xml", """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1"><c r="A1" t="s"><v>0</v></c></row>
                  </sheetData>
                </worksheet>
                """);
        }

        byte[] output = SheetTemplate.Render(ms.ToArray(), data: null)
            .SetCell("First", "B1", "InsertedMiddleColumn") // Must insert between A1 and C1 in ascending column order!
            .ReplaceText("First", "SHARED_TOKEN", "FIRST_ONLY")
            .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(output);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);

        // Verify ascending column order A1 -> B1 -> C1 in sheet1.xml
        XDocument s1Doc = pkg.LoadPartXml("xl/worksheets/sheet1.xml")!;
        string[] colRefs = s1Doc.Root!
            .Element(OpenXmlNamespaces.Main + "sheetData")!
            .Element(OpenXmlNamespaces.Main + "row")!
            .Elements(OpenXmlNamespaces.Main + "c")
            .Select(c => c.Attribute("r")!.Value)
            .ToArray();
        Assert.Equal(["A1", "B1", "C1"], colRefs);

        Dictionary<CellAddress, ParsedCell> firstCells = wb.ReadWorksheetCells(wb.GetWorksheet("First"));
        Dictionary<CellAddress, ParsedCell> secondCells = wb.ReadWorksheetCells(wb.GetWorksheet("Second"));

        Assert.Equal("FIRST_ONLY", firstCells[CellAddress.Parse("A1")].RawText);
        Assert.Equal("InsertedMiddleColumn", firstCells[CellAddress.Parse("B1")].RawText);
        Assert.Equal("FIRST_ONLY", firstCells[CellAddress.Parse("C1")].RawText);

        // Second sheet still holds original "SHARED_TOKEN"!
        Assert.Equal("SHARED_TOKEN", secondCells[CellAddress.Parse("A1")].RawText);
    }

    [Fact]
    public void MissingPropertyBehavior_HonorsEmptyKeepPlaceholderAndThrowModes()
    {
        byte[] tpl = BuildMinimalWorkbook(
            sharedStringsXml: """
                <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
                  <si><t>Code: {{MissingCode}}</t></si>
                </sst>
                """,
            sheet1Xml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData>
                </worksheet>
                """);

        // 1. Default Empty
        byte[] emptyOut = SheetTemplate.Render(tpl, new { }).ToExcelBytes();
        WorkbookStructure wbEmpty = WorkbookStructure.Load(XlsxPackage.Load(emptyOut));
        Assert.Equal("Code: ", wbEmpty.ReadWorksheetCells(wbEmpty.Worksheets[0])[CellAddress.Parse("A1")].RawText);

        // 2. KeepPlaceholder
        byte[] keepOut = SheetTemplate.Render(tpl, new { }, new TemplateOptions
        {
            MissingPropertyBehavior = MissingPropertyBehavior.KeepPlaceholder
        }).ToExcelBytes();
        WorkbookStructure wbKeep = WorkbookStructure.Load(XlsxPackage.Load(keepOut));
        Assert.Equal("Code: {{MissingCode}}", wbKeep.ReadWorksheetCells(wbKeep.Worksheets[0])[CellAddress.Parse("A1")].RawText);

        // 3. Throw
        Assert.Throws<TemplateBindingException>(() =>
            SheetTemplate.Render(tpl, new { }, new TemplateOptions
            {
                MissingPropertyBehavior = MissingPropertyBehavior.Throw
            }));
    }

    [Fact]
    public void CompiledSheetTemplate_IsThreadSafeAcross64ConcurrentRenders()
    {
        CompiledSheetTemplate compiled = SheetTemplate.Compile(GetGoldenPath("02_report_multipage.xlsx"));
        byte[][] outputs = new byte[64][];

        Parallel.For(0, outputs.Length, i =>
        {
            string code = string.Concat("FAC-", i.ToString("D3", CultureInfo.InvariantCulture));
            string user = string.Concat("Operator-", i.ToString(CultureInfo.InvariantCulture));

            outputs[i] = compiled.Render(new
                {
                    PrintDate = new DateTime(2026, 12, 25, 10, i % 60, 0),
                    PrintBy = user,
                    Items = Array.Empty<object>()
                })
                .SetCell("B2", code)
                .ToExcelBytes();
        });

        for (int i = 0; i < outputs.Length; i++)
        {
            string expectedCode = string.Concat("FAC-", i.ToString("D3", CultureInfo.InvariantCulture));
            string expectedUser = string.Concat("Operator-", i.ToString(CultureInfo.InvariantCulture));

            WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(outputs[i]));
            Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(wb.GetWorksheet("Report"));

            Assert.Equal(expectedCode, cells[CellAddress.Parse("B2")].RawText);
            Assert.Equal(expectedUser, cells[CellAddress.Parse("B3")].RawText);
        }
    }

    [Fact]
    public void BorderedUnformattedDateCell_PaddedSmartMarker_AndStaleFormulaError_AreHandledCleanly()
    {
        using MemoryStream ms = new();
        using (ZipArchive zip = new(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteXmlEntry(zip, "[Content_Types].xml", """
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
                  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
                </Types>
                """);
            WriteXmlEntry(zip, "_rels/.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);
            WriteXmlEntry(zip, "xl/workbook.xml", """
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
                </workbook>
                """);
            WriteXmlEntry(zip, "xl/_rels/workbook.xml.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
                  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
                </Relationships>
                """);

            // Style index 1 has a thin border (borderId="1") and bold font (fontId="1"), but General number format (numFmtId="0")
            WriteXmlEntry(zip, "xl/styles.xml", """
                <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <fonts count="2">
                    <font><sz val="11"/><name val="Calibri"/></font>
                    <font><b/><sz val="11"/><name val="Calibri"/></font>
                  </fonts>
                  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
                  <borders count="2">
                    <border><left/><right/><top/><bottom/></border>
                    <border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border>
                  </borders>
                  <cellXfs count="2">
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
                    <xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"/>
                  </cellXfs>
                </styleSheet>
                """);

            // Entry 0: Date placeholder; Entry 1: Qty; Entry 2: Smart Marker with accidental outer whitespace
            WriteXmlEntry(zip, "xl/sharedStrings.xml", """
                <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="3">
                  <si><t>{{SignDate}}</t></si>
                  <si><t>{{Qty}}</t></si>
                  <si><t xml:space="preserve">  &amp;=UnitPrice(numeric)  </t></si>
                </sst>
                """);

            // D1 has formula =B1*C1 currently carrying stale template error t="e" and <v>#VALUE!</v>
            WriteXmlEntry(zip, "xl/worksheets/sheet1.xml", """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1">
                      <c r="A1" s="1" t="s"><v>0</v></c>
                      <c r="B1" s="1" t="s"><v>1</v></c>
                      <c r="C1" s="1" t="s"><v>2</v></c>
                      <c r="D1" s="1" t="e"><f>B1*C1</f><v>#VALUE!</v></c>
                    </row>
                  </sheetData>
                </worksheet>
                """);
        }

        var data = new
        {
            SignDate = new DateTime(2026, 12, 25),
            Qty = 4,
            UnitPrice = 250_000m
        };

        byte[] output = SheetTemplate.Render(ms.ToArray(), data, new TemplateOptions { AllowSmartMarkers = true })
            .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(output);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(wb.Worksheets[0]);

        // 1. Bordered cell A1 received cloned style index 2 preserving borderId="1" & fontId="1" while adding Date numFmtId="14"
        ParsedCell a1 = cells[CellAddress.Parse("A1")];
        Assert.Equal(OpenXmlCellKind.DateTime, a1.Kind);
        Assert.Equal(new DateTime(2026, 12, 25), a1.DateTimeValue);
        Assert.Equal(2, a1.StyleIndex);

        XDocument stylesXml = pkg.LoadPartXml("xl/styles.xml")!;
        XElement clonedXf = stylesXml.Root!
            .Element(OpenXmlNamespaces.Main + "cellXfs")!
            .Elements(OpenXmlNamespaces.Main + "xf")
            .ElementAt(2);
        Assert.Equal("14", clonedXf.Attribute("numFmtId")?.Value);
        Assert.Equal("1", clonedXf.Attribute("borderId")?.Value);
        Assert.Equal("1", clonedXf.Attribute("fontId")?.Value);

        // 2. Padded Smart Marker bound as native Number (not String)
        ParsedCell c1 = cells[CellAddress.Parse("C1")];
        Assert.Equal(OpenXmlCellKind.Number, c1.Kind);
        Assert.Equal(250_000d, c1.NumericValue);

        // 3. Formula cell D1 had stale t="e" and <v>#VALUE!</v> stripped cleanly
        XDocument sheetXml = pkg.LoadPartXml("xl/worksheets/sheet1.xml")!;
        XElement d1El = sheetXml.Root!
            .Element(OpenXmlNamespaces.Main + "sheetData")!
            .Element(OpenXmlNamespaces.Main + "row")!
            .Elements(OpenXmlNamespaces.Main + "c")
            .First(c => c.Attribute("r")?.Value == "D1");
        Assert.Null(d1El.Attribute("t"));
        Assert.Null(d1El.Element(OpenXmlNamespaces.Main + "v"));
        Assert.Equal("B1*C1", d1El.Element(OpenXmlNamespaces.Main + "f")?.Value);
    }

    private static byte[] BuildMinimalWorkbook(string sharedStringsXml, string sheet1Xml)
    {
        using MemoryStream ms = new();
        using (ZipArchive zip = new(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteXmlEntry(zip, "[Content_Types].xml", """
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
                  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
                </Types>
                """);
            WriteXmlEntry(zip, "_rels/.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);
            WriteXmlEntry(zip, "xl/workbook.xml", """
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
                </workbook>
                """);
            WriteXmlEntry(zip, "xl/_rels/workbook.xml.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
                  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
                </Relationships>
                """);
            WriteXmlEntry(zip, "xl/styles.xml", """
                <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <cellXfs count="2">
                    <xf numFmtId="0"/>
                    <xf numFmtId="3" applyNumberFormat="1"/>
                  </cellXfs>
                </styleSheet>
                """);
            WriteXmlEntry(zip, "xl/sharedStrings.xml", sharedStringsXml);
            WriteXmlEntry(zip, "xl/worksheets/sheet1.xml", sheet1Xml);
        }

        return ms.ToArray();
    }

    private static void WriteXmlEntry(ZipArchive zip, string path, string xml)
    {
        using Stream s = zip.CreateEntry(path).Open();
        byte[] bytes = Encoding.UTF8.GetBytes(xml);
        s.Write(bytes, 0, bytes.Length);
    }
}
