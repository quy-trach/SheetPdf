using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using SheetPdf.Bridge;
using SheetPdf.OpenXml;

namespace SheetPdf.Tests;

public sealed class PdfTextBoxAndMultiBlockTests
{
    [Fact]
    public void DrawTextInBox_LongUnbrokenStringAndCjk_WrapsAndEmitsClipRegionWithZeroOverflow()
    {
        FontRegistry fonts = new FontRegistry().UseSystemFonts();
        PdfDocument doc = new();
        PdfPageCanvas page = doc.AddPage(PdfSize.A4Portrait);

        string longCode = "0058772B4C - FD52C2777B39188A3ADCB1AF690F6345249339B8C53F9CC75F958C1615B";
        string multilingual = "Phòng Kỹ Thuật Phần Mềm / 軟體研發部門 — Báo cáo kiểm tra dàn trang tự động xuống dòng";

        double boxWidth = 150.0;
        double measuredCodeHeight = PdfPageCanvas.MeasureTextBoxHeight(longCode, boxWidth, 10.0, fonts);
        Assert.True(measuredCodeHeight >= 30.0, $"Expected multi-line height >= 30pt for long hash, got {measuredCodeHeight}");

        double drawnCodeHeight = page.DrawTextInBox(
            longCode,
            x: 40,
            y: 50,
            width: boxWidth,
            height: measuredCodeHeight + 8.0,
            fontSize: 10.0,
            fonts: fonts,
            horizontalAlignment: PdfTextAlignment.Left,
            verticalAlignment: PdfVerticalAlignment.Middle,
            clip: true);

        Assert.Equal(measuredCodeHeight, drawnCodeHeight, precision: 4);

        double drawnMultiHeight = page.DrawTextInBox(
            multilingual,
            x: 40,
            y: 140,
            width: 160.0,
            height: 30.0, // intentionally tight to verify clipping skips/clips overflowing lines cleanly
            fontSize: 10.0,
            fonts: fonts,
            horizontalAlignment: PdfTextAlignment.Center,
            verticalAlignment: PdfVerticalAlignment.Top,
            clip: true);

        Assert.True(drawnMultiHeight > 30.0);
        Assert.Equal(0, page.GraphicsStateDepth);

        string streamText = page.GetContentText();
        Assert.Contains("re W n", streamText, StringComparison.Ordinal);

        byte[] pdfBytes = doc.ToBytes();
        Assert.StartsWith("%PDF-1.4", Encoding.ASCII.GetString(pdfBytes, 0, 8), StringComparison.Ordinal);
    }

    [Fact]
    public void DrawTextInBox_Standard14AndEmptyAndValidation_BehaveCleanly()
    {
        PdfDocument doc = new();
        PdfPageCanvas page = doc.AddPage(PdfSize.A4Portrait);

        double emptyHeight = page.DrawTextInBox(string.Empty, 20, 20, 100, 30, 10.0, PdfStandardFont.Helvetica);
        Assert.Equal(0.0, emptyHeight);
        Assert.Equal(0.0, PdfPageCanvas.MeasureTextBoxHeight(string.Empty, 100, 10.0, PdfStandardFont.Helvetica));

        string sample = "Alpha Bravo Charlie Delta Echo Foxtrot Golf Hotel India Juliet";
        double measured = PdfPageCanvas.MeasureTextBoxHeight(sample, 90.0, 10.0, PdfStandardFont.HelveticaBold, lineHeightMultiplier: 1.3);
        double rendered = page.DrawTextInBox(
            sample,
            x: 30,
            y: 40,
            width: 90.0,
            height: measured + 10.0,
            fontSize: 10.0,
            font: PdfStandardFont.HelveticaBold,
            color: PdfColor.Navy,
            horizontalAlignment: PdfTextAlignment.Right,
            verticalAlignment: PdfVerticalAlignment.Bottom,
            lineHeightMultiplier: 1.3,
            clip: false);

        Assert.Equal(measured, rendered, precision: 4);
        Assert.True(measured >= 39.0);
        Assert.DoesNotContain("re W n", page.GetContentText(), StringComparison.Ordinal);

        Assert.Throws<ArgumentOutOfRangeException>(() => page.DrawTextInBox("Hi", 0, 0, 0, 20, 10.0));
        Assert.Throws<ArgumentOutOfRangeException>(() => page.DrawTextInBox("Hi", 0, 0, 100, -1, 10.0));
        Assert.Throws<ArgumentOutOfRangeException>(() => page.DrawTextInBox("Hi", 0, 0, 100, 20, 0));
    }

    [Fact]
    public void AddHorizontalPageBreak_EmitsValidOoxmlRowBreaks_AndExcelToPdfSplitsPagesExactly()
    {
        byte[] template = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:B10"/>
                  <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>Row 1</t></is></c></row>
                    <row r="2"><c r="A2" t="inlineStr"><is><t>Row 2</t></is></c></row>
                    <row r="3"><c r="A3" t="inlineStr"><is><t>Row 3</t></is></c></row>
                    <row r="4"><c r="A4" t="inlineStr"><is><t>Row 4</t></is></c></row>
                    <row r="5"><c r="A5" t="inlineStr"><is><t>Row 5</t></is></c></row>
                    <row r="6"><c r="A6" t="inlineStr"><is><t>Row 6</t></is></c></row>
                    <row r="7"><c r="A7" t="inlineStr"><is><t>Row 7</t></is></c></row>
                    <row r="8"><c r="A8" t="inlineStr"><is><t>Row 8</t></is></c></row>
                    <row r="9"><c r="A9" t="inlineStr"><is><t>Row 9</t></is></c></row>
                    <row r="10"><c r="A10" t="inlineStr"><is><t>Row 10</t></is></c></row>
                  </sheetData>
                  <pageMargins left="0.5" right="0.5" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>
                  <pageSetup paperSize="9" orientation="portrait"/>
                </worksheet>
                """);

        RenderedWorkbook wb = SheetTemplate.Render(template, new { })
            .AddHorizontalPageBreak(3)
            .AddHorizontalPageBreak(7);

        byte[] xlsxBytes = wb.ToExcelBytes();
        XlsxPackage pkg = XlsxPackage.Load(xlsxBytes);
        WorkbookStructure structure = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(structure.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);

        // Verify <rowBreaks> position in strict OOXML order (after pageSetup) and attributes
        List<string> children = doc.Root!.Elements().Select(e => e.Name.LocalName).ToList();
        int setupIdx = children.IndexOf("pageSetup");
        int breaksIdx = children.IndexOf("rowBreaks");
        Assert.True(breaksIdx > setupIdx, "<rowBreaks> must appear after <pageSetup>.");

        XElement rowBreaksEl = doc.Root!.Element(ns + "rowBreaks")!;
        Assert.Equal("2", rowBreaksEl.Attribute("count")?.Value);
        Assert.Equal("2", rowBreaksEl.Attribute("manualBreakCount")?.Value);
        List<string> ids = rowBreaksEl.Elements(ns + "brk").Select(b => b.Attribute("id")!.Value).ToList();
        Assert.Equal(["3", "7"], ids);

        // Export to PDF: 10 short rows would normally fit on 1 page, but 2 manual breaks MUST force 3 pages!
        PdfDocument pdf = wb.ToPdfDocument(new PdfExportOptions
        {
            Fonts = new FontRegistry().UseSystemFonts(),
            FitToPagesWide = true
        });
        Assert.Equal(3, pdf.Pages.Count);
    }

    [Fact]
    public void TableRowRepeater_ShiftsExistingHorizontalPageBreaksDownstream()
    {
        byte[] template = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:A6"/>
                  <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>Header</t></is></c></row>
                    <row r="2"><c r="A2" t="inlineStr"><is><t>{{Items.Name}}</t></is></c></row>
                    <row r="3"><c r="A3" t="inlineStr"><is><t>Footer</t></is></c></row>
                    <row r="4"><c r="A4" t="inlineStr"><is><t>Page 2 Start</t></is></c></row>
                  </sheetData>
                  <rowBreaks count="1" manualBreakCount="1"><brk id="3" max="16383" man="1"/></rowBreaks>
                </worksheet>
                """);

        byte[] outBytes = SheetTemplate.Render(template, new
        {
            Items = new[] { new { Name = "A" }, new { Name = "B" }, new { Name = "C" }, new { Name = "D" } }
        }).ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(outBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);

        // Row 2 expanded by +3 -> break after row 3 MUST shift to row 6
        XElement brk = doc.Root!.Element(ns + "rowBreaks")!.Element(ns + "brk")!;
        Assert.Equal("6", brk.Attribute("id")?.Value);
    }

    [Fact]
    public void MultiRowBlockRepeater_WithPageBreakAndNestedInnerTable_ExpandsFormPerRecordWithExactFormulasAndPdfPages()
    {
        byte[] template = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:C10"/>
                  <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>{{#Records:pagebreak}}</t></is></c></row>
                    <row r="2" ht="24" customHeight="1"><c r="A2" t="inlineStr"><is><t>Approval Form #{{$index}} - {{PrintBy}}</t></is></c></row>
                    <row r="3"><c r="A3" t="inlineStr"><is><t>Code: {{Code}}</t></is></c><c r="B3" t="inlineStr"><is><t>{{FullName}}</t></is></c></row>
                    <row r="4"><c r="A4" t="inlineStr"><is><t>{{Details.Label}}</t></is></c><c r="B4" t="inlineStr"><is><t>{{Details.Amount}}</t></is></c></row>
                    <row r="5"><c r="A5" t="inlineStr"><is><t>Total</t></is></c><c r="B5"><f>SUM(B4:B4)</f></c></row>
                    <row r="6" ht="30" customHeight="1"><c r="A6" t="inlineStr"><is><t>Approved by:</t></is></c><c r="C6" t="inlineStr"><is><t>Checked by:</t></is></c></row>
                    <row r="7"><c r="A7" t="inlineStr"><is><t>{{/Records}}</t></is></c></row>
                  </sheetData>
                  <mergeCells count="1"><mergeCell ref="A2:C2"/></mergeCells>
                  <pageMargins left="0.5" right="0.5" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>
                  <pageSetup paperSize="9" orientation="portrait"/>
                </worksheet>
                """);

        var model = new
        {
            PrintBy = "AdminUser",
            Records = new[]
            {
                new
                {
                    Code = "EMP-01",
                    FullName = "Nguyễn Văn An",
                    Details = new[]
                    {
                        new { Label = "Base", Amount = 5_000_000m },
                        new { Label = "Bonus", Amount = 1_500_000m }
                    }
                },
                new
                {
                    Code = "EMP-02",
                    FullName = "Trần Thị Bình",
                    Details = new[]
                    {
                        new { Label = "Base", Amount = 6_000_000m },
                        new { Label = "Allowance", Amount = 500_000m },
                        new { Label = "Overtime", Amount = 750_000m },
                        new { Label = "Bonus", Amount = 250_000m }
                    }
                },
                new
                {
                    Code = "EMP-03",
                    FullName = "Lê Minh Châu",
                    Details = new[]
                    {
                        new { Label = "Base", Amount = 8_000_000m }
                    }
                }
            }
        };

        RenderedWorkbook wb = SheetTemplate.Render(template, model);
        byte[] xlsxBytes = wb.ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(xlsxBytes);
        WorkbookStructure structure = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(structure.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);

        // Record 1: rows 1..6 (2 details at rows 3..4, Total at row 5 = SUM(B3:B4), Sign at row 6) -> page break after row 6
        // Record 2: rows 7..14 (4 details at rows 9..12, Total at row 13 = SUM(B9:B12), Sign at row 14) -> page break after row 14
        // Record 3: rows 15..19 (1 detail at row 17, Total at row 18 = SUM(B17:B17), Sign at row 19) -> no trailing break
        Assert.Equal("Approval Form #1 - AdminUser", GetCellString(doc, ns, "A1", structure.SharedStrings));
        Assert.Equal("Code: EMP-01", GetCellString(doc, ns, "A2", structure.SharedStrings));
        Assert.Equal("SUM(B3:B4)", GetCellFormula(doc, ns, "B5"));

        Assert.Equal("Approval Form #2 - AdminUser", GetCellString(doc, ns, "A7", structure.SharedStrings));
        Assert.Equal("Code: EMP-02", GetCellString(doc, ns, "A8", structure.SharedStrings));
        Assert.Equal("SUM(B9:B12)", GetCellFormula(doc, ns, "B13"));

        Assert.Equal("Approval Form #3 - AdminUser", GetCellString(doc, ns, "A15", structure.SharedStrings));
        Assert.Equal("Code: EMP-03", GetCellString(doc, ns, "A16", structure.SharedStrings));
        Assert.Equal("SUM(B17:B17)", GetCellFormula(doc, ns, "B18"));

        // Verify cloned title merges at rows 1, 7, 15
        List<string> mergeRefs = doc.Root!.Element(ns + "mergeCells")!
            .Elements(ns + "mergeCell")
            .Select(m => m.Attribute("ref")!.Value)
            .ToList();
        Assert.Equal(["A1:C1", "A7:C7", "A15:C15"], mergeRefs);

        // Verify exact manual page breaks after rows 6 and 14
        List<string> breakIds = doc.Root!.Element(ns + "rowBreaks")!
            .Elements(ns + "brk")
            .Select(b => b.Attribute("id")!.Value)
            .ToList();
        Assert.Equal(["6", "14"], breakIds);

        // Verify live formula evaluator computes exact sums for each record AND PDF renders EXACTLY 3 pages!
        ExcelFormulaEvaluator evaluator = new(structure);
        WorksheetDescriptor sheet = structure.GetWorksheet();
        Assert.Equal(6_500_000.0, evaluator.TryEvaluate(sheet, CellAddress.Parse("B5")));
        Assert.Equal(7_500_000.0, evaluator.TryEvaluate(sheet, CellAddress.Parse("B13")));
        Assert.Equal(8_000_000.0, evaluator.TryEvaluate(sheet, CellAddress.Parse("B18")));

        PdfDocument pdf = wb.ToPdfDocument(new PdfExportOptions
        {
            Fonts = new FontRegistry().UseSystemFonts(),
            FitToPagesWide = true
        });
        Assert.Equal(3, pdf.Pages.Count);
    }

    [Fact]
    public void MultiRowBlockRepeater_EmptyCollectionAndDownstreamShift_WorkCleanly()
    {
        byte[] template = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:B7"/>
                  <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>Report Top</t></is></c></row>
                    <row r="2"><c r="A2" t="inlineStr"><is><t>{{#Blocks}}</t></is></c></row>
                    <row r="3"><c r="A3" t="inlineStr"><is><t>{{Name}}</t></is></c></row>
                    <row r="4"><c r="A4" t="inlineStr"><is><t>{{Code}}</t></is></c></row>
                    <row r="5"><c r="A5" t="inlineStr"><is><t>{{/Blocks}}</t></is></c></row>
                    <row r="6"><c r="A6" t="inlineStr"><is><t>Grand Footer</t></is></c></row>
                  </sheetData>
                  <mergeCells count="1"><mergeCell ref="A6:B6"/></mergeCells>
                </worksheet>
                """);

        // 1. RemoveRow on empty collection -> rows 2..5 removed (netDelta = -4), Grand Footer shifts from row 6 -> row 2
        byte[] removedBytes = SheetTemplate.Render(
            template,
            new { Blocks = Array.Empty<object>() },
            new TemplateOptions { EmptyCollectionBehavior = EmptyCollectionBehavior.RemoveRow }).ToExcelBytes();

        XlsxPackage pkgRemoved = XlsxPackage.Load(removedBytes);
        WorkbookStructure wbRemoved = WorkbookStructure.Load(pkgRemoved);
        XDocument docRemoved = pkgRemoved.LoadPartXml(wbRemoved.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(docRemoved.Root!);
        Assert.Equal("Grand Footer", GetCellString(docRemoved, ns, "A2", wbRemoved.SharedStrings));
        Assert.Equal("A2:B2", docRemoved.Root!.Element(ns + "mergeCells")!.Element(ns + "mergeCell")!.Attribute("ref")!.Value);

        // 2. KeepBlankRow on empty collection -> 2 marker rows removed, 2 cleared body rows kept (netDelta = -2), Footer at row 4
        byte[] blankBytes = SheetTemplate.Render(
            template,
            new { Blocks = Array.Empty<object>() },
            new TemplateOptions { EmptyCollectionBehavior = EmptyCollectionBehavior.KeepBlankRow }).ToExcelBytes();

        XlsxPackage pkgBlank = XlsxPackage.Load(blankBytes);
        WorkbookStructure wbBlank = WorkbookStructure.Load(pkgBlank);
        XDocument docBlank = pkgBlank.LoadPartXml(wbBlank.GetWorksheet().PartPath)!;
        Assert.Equal("Grand Footer", GetCellString(docBlank, ns, "A4", wbBlank.SharedStrings));
        Assert.Equal("A4:B4", docBlank.Root!.Element(ns + "mergeCells")!.Element(ns + "mergeCell")!.Attribute("ref")!.Value);
    }

    [Fact]
    public void MultiRowBlockRepeater_UnclosedMarker_ThrowsTemplateBindingException()
    {
        byte[] broken = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:A3"/>
                  <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>{{#Items}}</t></is></c></row>
                    <row r="2"><c r="A2" t="inlineStr"><is><t>{{Name}}</t></is></c></row>
                  </sheetData>
                </worksheet>
                """);

        Assert.Throws<TemplateBindingException>(() =>
            SheetTemplate.Render(broken, new { Items = new[] { new { Name = "Test" } } }));
    }

    [Fact]
    public void MultiRowBlockRepeater_ExpandsWorkbookPrintAreaDefinedNameAcrossAllGeneratedBlocks()
    {
        byte[] template = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:B4"/>
                  <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>{{#Cards:pagebreak}}</t></is></c></row>
                    <row r="2"><c r="A2" t="inlineStr"><is><t>Card #{{$index}}</t></is></c><c r="B2" t="inlineStr"><is><t>{{Title}}</t></is></c></row>
                    <row r="3"><c r="A3" t="inlineStr"><is><t>Detail</t></is></c><c r="B3" t="inlineStr"><is><t>{{Note}}</t></is></c></row>
                    <row r="4"><c r="A4" t="inlineStr"><is><t>{{/Cards}}</t></is></c></row>
                  </sheetData>
                </worksheet>
                """,
            definedNamesXml: "<definedNames><definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">Sheet1!$A$1:$B$4</definedName></definedNames>");

        RenderedWorkbook wb = SheetTemplate.Render(template, new
        {
            Cards = new[]
            {
                new { Title = "Alpha", Note = "First" },
                new { Title = "Beta", Note = "Second" },
                new { Title = "Gamma", Note = "Third" }
            }
        });

        byte[] xlsxBytes = wb.ToExcelBytes();
        XlsxPackage pkg = XlsxPackage.Load(xlsxBytes);
        XDocument wbDoc = pkg.LoadPartXml("xl/workbook.xml")!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(wbDoc.Root!);
        string printArea = wbDoc.Root!.Element(ns + "definedNames")!.Element(ns + "definedName")!.Value;

        // 3 cards x 2 rows = 6 rows (rows 1..6), Print_Area expanded from $A$1:$B$4 -> $A$1:$B$6
        Assert.Equal("Sheet1!$A$1:$B$6", printArea);

        PdfDocument pdf = wb.ToPdfDocument(new PdfExportOptions
        {
            Fonts = new FontRegistry().UseSystemFonts(),
            FitToPagesWide = true
        });
        Assert.Equal(3, pdf.Pages.Count);
    }

    [Fact]
    public void MultiRowBlockRepeater_KeepPlaceholderOnMissingFirstBlock_StillExpandsSubsequentBlock()
    {
        byte[] template = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:A6"/>
                  <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>{{#MissingBlock}}</t></is></c></row>
                    <row r="2"><c r="A2" t="inlineStr"><is><t>{{Nope}}</t></is></c></row>
                    <row r="3"><c r="A3" t="inlineStr"><is><t>{{/MissingBlock}}</t></is></c></row>
                    <row r="4"><c r="A4" t="inlineStr"><is><t>{{#RealBlocks}}</t></is></c></row>
                    <row r="5"><c r="A5" t="inlineStr"><is><t>{{Title}}</t></is></c></row>
                    <row r="6"><c r="A6" t="inlineStr"><is><t>{{/RealBlocks}}</t></is></c></row>
                  </sheetData>
                </worksheet>
                """);

        byte[] outBytes = SheetTemplate.Render(
            template,
            new { RealBlocks = new[] { new { Title = "First" }, new { Title = "Second" } } },
            new TemplateOptions { MissingPropertyBehavior = MissingPropertyBehavior.KeepPlaceholder }).ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(outBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);

        Assert.Equal("{{#MissingBlock}}", GetCellString(doc, ns, "A1", wb.SharedStrings));
        Assert.Equal("First", GetCellString(doc, ns, "A4", wb.SharedStrings));
        Assert.Equal("Second", GetCellString(doc, ns, "A5", wb.SharedStrings));
    }

    [Fact]
    public void MultiRowBlockRepeater_ShiftsDownstreamHyperlinksConditionalFormattingAndDrawings()
    {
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
                  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
                </Types>
                """);
            WriteZipEntry(zip, "_rels/.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);
            WriteZipEntry(zip, "xl/workbook.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
                </workbook>
                """);
            WriteZipEntry(zip, "xl/_rels/workbook.xml.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                </Relationships>
                """);
            WriteZipEntry(zip, "xl/worksheets/_rels/sheet1.xml.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/>
                </Relationships>
                """);
            WriteZipEntry(zip, "xl/drawings/drawing1.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">
                  <xdr:twoCellAnchor>
                    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                    <xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
                  </xdr:twoCellAnchor>
                </xdr:wsDr>
                """);
            WriteZipEntry(zip, "xl/worksheets/sheet1.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <dimension ref="A1:A6"/>
                  <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>{{#Blocks}}</t></is></c></row>
                    <row r="2"><c r="A2" t="inlineStr"><is><t>{{Name}}</t></is></c></row>
                    <row r="3"><c r="A3" t="inlineStr"><is><t>{{Code}}</t></is></c></row>
                    <row r="4"><c r="A4" t="inlineStr"><is><t>{{/Blocks}}</t></is></c></row>
                    <row r="6"><c r="A6" t="inlineStr"><is><t>Footer Link</t></is></c></row>
                  </sheetData>
                  <conditionalFormatting sqref="A6:B6"/>
                  <hyperlinks><hyperlink ref="A6" r:id="rId2"/></hyperlinks>
                  <drawing r:id="rId1"/>
                </worksheet>
                """);
        }

        // 3 blocks x 2 rows = 6 rows (original 4 rows -> netDelta = +2). Row 6 shifts to row 8; 0-based drawing row 5->7, 7->9.
        byte[] outBytes = SheetTemplate.Render(ms.ToArray(), new
        {
            Blocks = new[]
            {
                new { Name = "A", Code = "1" },
                new { Name = "B", Code = "2" },
                new { Name = "C", Code = "3" }
            }
        }).ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(outBytes);
        XDocument sheetDoc = pkg.LoadPartXml("xl/worksheets/sheet1.xml")!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(sheetDoc.Root!);
        Assert.Equal("A8:B8", sheetDoc.Root!.Element(ns + "conditionalFormatting")!.Attribute("sqref")!.Value);
        Assert.Equal("A8", sheetDoc.Root!.Element(ns + "hyperlinks")!.Element(ns + "hyperlink")!.Attribute("ref")!.Value);

        XDocument drawDoc = pkg.LoadPartXml("xl/drawings/drawing1.xml")!;
        XNamespace xdr = drawDoc.Root!.Name.Namespace;
        XElement anchor = drawDoc.Root!.Element(xdr + "twoCellAnchor")!;
        Assert.Equal("7", anchor.Element(xdr + "from")!.Element(xdr + "row")!.Value);
        Assert.Equal("9", anchor.Element(xdr + "to")!.Element(xdr + "row")!.Value);
    }

    [Fact]
    public void MultiRowBlockRepeater_UpdatesCrossSheetFormulasByExactNetDelta()
    {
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
                  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                </Types>
                """);
            WriteZipEntry(zip, "_rels/.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);
            WriteZipEntry(zip, "xl/workbook.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets>
                    <sheet name="Forms" sheetId="1" r:id="rId1"/>
                    <sheet name="Summary" sheetId="2" r:id="rId2"/>
                  </sheets>
                </workbook>
                """);
            WriteZipEntry(zip, "xl/_rels/workbook.xml.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
                </Relationships>
                """);
            // Forms: rows 1..5 (3 body rows + 2 markers = 5 rows), Footer value at B6=999
            // 3 items x 3 body rows = 9 rows -> netDelta = 9 - 5 = +4 -> Footer moves from B6 to B10!
            WriteZipEntry(zip, "xl/worksheets/sheet1.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:B6"/>
                  <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>{{#Blocks}}</t></is></c></row>
                    <row r="2"><c r="A2" t="inlineStr"><is><t>{{Name}}</t></is></c></row>
                    <row r="3"><c r="A3" t="inlineStr"><is><t>Mid</t></is></c></row>
                    <row r="4"><c r="A4" t="inlineStr"><is><t>End</t></is></c></row>
                    <row r="5"><c r="A5" t="inlineStr"><is><t>{{/Blocks}}</t></is></c></row>
                    <row r="6"><c r="A6" t="inlineStr"><is><t>Footer</t></is></c><c r="B6"><v>999</v></c></row>
                  </sheetData>
                </worksheet>
                """);
            WriteZipEntry(zip, "xl/worksheets/sheet2.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:A1"/>
                  <sheetData>
                    <row r="1"><c r="A1"><f>Forms!B6</f></c></row>
                  </sheetData>
                </worksheet>
                """);
        }

        byte[] outBytes = SheetTemplate.Render(ms.ToArray(), new
        {
            Blocks = new[] { new { Name = "R1" }, new { Name = "R2" }, new { Name = "R3" } }
        }).ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(outBytes);
        XDocument summaryDoc = pkg.LoadPartXml("xl/worksheets/sheet2.xml")!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(summaryDoc.Root!);

        // Must shift by exact netDelta (+4): Forms!B6 -> Forms!B10 (NOT itemCount - 1 = +2 -> Forms!B8!)
        Assert.Equal("Forms!B10", GetCellFormula(summaryDoc, ns, "A1"));
    }

    [Fact]
    public void MultiRowBlockRepeater_InnerTableMissingCollection_RespectsMissingPropertyBehavior()
    {
        byte[] template = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:A4"/>
                  <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>{{#Blocks}}</t></is></c></row>
                    <row r="2"><c r="A2" t="inlineStr"><is><t>{{Name}}</t></is></c></row>
                    <row r="3"><c r="A3" t="inlineStr"><is><t>{{MissingDetails.$index}}</t></is></c></row>
                    <row r="4"><c r="A4" t="inlineStr"><is><t>{{/Blocks}}</t></is></c></row>
                  </sheetData>
                </worksheet>
                """);

        var model = new { Blocks = new[] { new { Name = "Item1" } } };

        Assert.Throws<TemplateBindingException>(() =>
            SheetTemplate.Render(template, model, new TemplateOptions { MissingPropertyBehavior = MissingPropertyBehavior.Throw }));

        byte[] keptBytes = SheetTemplate.Render(template, model, new TemplateOptions { MissingPropertyBehavior = MissingPropertyBehavior.KeepPlaceholder }).ToExcelBytes();
        XlsxPackage pkg = XlsxPackage.Load(keptBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);
        Assert.Equal("Item1", GetCellString(doc, ns, "A1", wb.SharedStrings));
        Assert.Equal("{{MissingDetails.$index}}", GetCellString(doc, ns, "A2", wb.SharedStrings));
    }

    [Fact]
    public void MultiRowBlockRepeater_LargeRecordCountWithMergesAndPageBreaks_CompletesLinearlyWithoutQuadraticHang()
    {
        byte[] template = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:C7"/>
                  <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>{{#Records:pagebreak}}</t></is></c></row>
                    <row r="2"><c r="A2" t="inlineStr"><is><t>Form #{{$index}}</t></is></c></row>
                    <row r="3"><c r="A3" t="inlineStr"><is><t>{{Code}}</t></is></c><c r="B3" t="inlineStr"><is><t>{{Name}}</t></is></c></row>
                    <row r="4"><c r="A4" t="inlineStr"><is><t>{{Details.Label}}</t></is></c><c r="B4" t="inlineStr"><is><t>{{Details.Amount}}</t></is></c></row>
                    <row r="5"><c r="A5" t="inlineStr"><is><t>Total</t></is></c><c r="B5" t="inlineStr"><is><t>{{Total}}</t></is></c></row>
                    <row r="6"><c r="A6" t="inlineStr"><is><t>Approved</t></is></c></row>
                    <row r="7"><c r="A7" t="inlineStr"><is><t>{{/Records}}</t></is></c></row>
                  </sheetData>
                  <mergeCells count="2"><mergeCell ref="A2:C2"/><mergeCell ref="A6:C6"/></mergeCells>
                </worksheet>
                """);

        const int recordCount = 1_000;
        var records = Enumerable.Range(1, recordCount).Select(i => new
        {
            Code = $"EMP-{i:D4}",
            Name = $"Employee {i}",
            Total = i * 1_000m,
            Details = new[]
            {
                new { Label = "Base", Amount = i * 700m },
                new { Label = "Bonus", Amount = i * 300m }
            }
        }).ToList();

        System.Diagnostics.Stopwatch sw = System.Diagnostics.Stopwatch.StartNew();
        RenderedWorkbook wb = SheetTemplate.Render(template, new { Records = records });
        byte[] xlsxBytes = wb.ToExcelBytes();
        sw.Stop();

        Assert.True(xlsxBytes.Length > 0);
        // Previously O(N^2) in TableRowRepeater scanning 6,000+ emitted rows would take many seconds; now strictly linear O(N)
        Assert.True(sw.ElapsedMilliseconds < 5_000, $"1,000 multi-row blocks took too long: {sw.ElapsedMilliseconds} ms.");

        XlsxPackage pkg = XlsxPackage.Load(xlsxBytes);
        XDocument doc = pkg.LoadPartXml("xl/worksheets/sheet1.xml")!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);
        Assert.Equal("999", doc.Root!.Element(ns + "rowBreaks")!.Attribute("count")?.Value);
    }

    [Fact]
    public void FitPageBreakSectionsToOnePage_PreventsTrailingRowSpilloverAcrossTallFormBlocks()
    {
        byte[] template = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:B6"/>
                  <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>{{#Forms:pagebreak}}</t></is></c></row>
                    <row r="2" ht="40" customHeight="1"><c r="A2" t="inlineStr"><is><t>Form #{{$index}} - {{Title}}</t></is></c></row>
                    <row r="3" ht="40" customHeight="1"><c r="A3" t="inlineStr"><is><t>{{Lines.Label}}</t></is></c><c r="B3" t="inlineStr"><is><t>{{Lines.Val}}</t></is></c></row>
                    <row r="4" ht="50" customHeight="1"><c r="A4" t="inlineStr"><is><t>Signature Space</t></is></c></row>
                    <row r="5" ht="25" customHeight="1"><c r="A5" t="inlineStr"><is><t>Approved by:</t></is></c></row>
                    <row r="6"><c r="A6" t="inlineStr"><is><t>{{/Forms}}</t></is></c></row>
                  </sheetData>
                  <pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
                  <pageSetup paperSize="9" orientation="portrait"/>
                </worksheet>
                """);

        // Form 1 has 5 lines (fits naturally), Form 2 has 20 lines (915pt > 733pt printable height -> spills without FitPageBreakSectionsToOnePage!)
        var model = new
        {
            Forms = new[]
            {
                new { Title = "Short", Lines = Enumerable.Range(1, 5).Select(i => new { Label = $"Item {i}", Val = i * 100 }).ToList() },
                new { Title = "Tall", Lines = Enumerable.Range(1, 20).Select(i => new { Label = $"Item {i}", Val = i * 100 }).ToList() },
                new { Title = "Normal", Lines = Enumerable.Range(1, 8).Select(i => new { Label = $"Item {i}", Val = i * 100 }).ToList() }
            }
        };

        RenderedWorkbook wb = SheetTemplate.Render(template, model);
        FontRegistry fonts = new FontRegistry().UseSystemFonts();

        // Default behavior spills the 20-line tall block onto an extra page (> 3 pages)
        PdfDocument defaultPdf = wb.ToPdfDocument(new PdfExportOptions
        {
            Fonts = fonts,
            FitToPagesWide = true,
            FitPageBreakSectionsToOnePage = false
        });
        Assert.True(defaultPdf.Pages.Count > 3, $"Expected tall block to spill when FitPageBreakSectionsToOnePage=false, got {defaultPdf.Pages.Count} pages.");

        // With FitPageBreakSectionsToOnePage=true, all 3 forms MUST stay strictly 1 form per page (EXACTLY 3 pages!)
        PdfDocument fittedPdf = wb.ToPdfDocument(new PdfExportOptions
        {
            Fonts = fonts,
            FitToPagesWide = true,
            FitPageBreakSectionsToOnePage = true
        });
        Assert.Equal(3, fittedPdf.Pages.Count);
    }

    private static string GetCellString(XDocument doc, XNamespace ns, string cellRef, SharedStringTable sst)
    {
        XElement? cell = FindCell(doc, ns, cellRef);
        Assert.NotNull(cell);
        string? t = cell!.Attribute("t")?.Value;
        if (string.Equals(t, "inlineStr", StringComparison.Ordinal))
        {
            return cell.Element(ns + "is")!.Element(ns + "t")!.Value;
        }

        Assert.Equal("s", t);
        int idx = int.Parse(cell.Element(ns + "v")!.Value, CultureInfo.InvariantCulture);
        return sst.GetTextOrEmpty(idx);
    }

    private static string? GetCellFormula(XDocument doc, XNamespace ns, string cellRef) =>
        FindCell(doc, ns, cellRef)?.Element(ns + "f")?.Value;

    private static XElement? FindCell(XDocument doc, XNamespace ns, string cellRef) =>
        doc.Root!
            .Element(ns + "sheetData")!
            .Elements(ns + "row")
            .SelectMany(r => r.Elements(ns + "c"))
            .FirstOrDefault(c => string.Equals(c.Attribute("r")?.Value, cellRef, StringComparison.OrdinalIgnoreCase));

    private static byte[] BuildMinimalWorkbook(string sheetXml, string? definedNamesXml = null)
    {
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
                </Types>
                """);
            WriteZipEntry(zip, "_rels/.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);
            WriteZipEntry(zip, "xl/workbook.xml", $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
                  {definedNamesXml ?? string.Empty}
                </workbook>
                """);
            WriteZipEntry(zip, "xl/_rels/workbook.xml.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                </Relationships>
                """);
            WriteZipEntry(zip, "xl/worksheets/sheet1.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + sheetXml);
        }

        return ms.ToArray();
    }

    private static void WriteZipEntry(ZipArchive zip, string path, string content)
    {
        ZipArchiveEntry entry = zip.CreateEntry(path, CompressionLevel.Fastest);
        using StreamWriter writer = new(entry.Open(), new UTF8Encoding(false));
        writer.Write(content);
    }
}
