using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Tests;

public sealed class OpenXmlAnatomyTests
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
    [InlineData(1, "A")]
    [InlineData(26, "Z")]
    [InlineData(27, "AA")]
    [InlineData(52, "AZ")]
    [InlineData(702, "ZZ")]
    [InlineData(703, "AAA")]
    [InlineData(16384, "XFD")]
    public void CellAddress_ColumnConversion_RoundTripsAccurately(int columnIndex, string expectedLetters)
    {
        string actualLetters = CellAddress.ColumnIndexToName(columnIndex);
        Assert.Equal(expectedLetters, actualLetters);
        Assert.Equal(columnIndex, CellAddress.ColumnNameToIndex(expectedLetters));
        Assert.Equal(columnIndex, CellAddress.ColumnNameToIndex(expectedLetters.ToLowerInvariant()));
    }

    [Fact]
    public void CellAddress_And_CellRange_SupportAbsoluteMarkersAndRowShifting()
    {
        CellAddress pinned = CellAddress.Parse("$A$10");
        Assert.True(pinned.IsColumnAbsolute);
        Assert.True(pinned.IsRowAbsolute);
        Assert.Equal("$A$10", pinned.ShiftRow(5, shiftAbsolute: false).ToString());
        Assert.Equal("$A$15", pinned.ShiftRow(5, shiftAbsolute: true).ToString());

        CellAddress relative = CellAddress.Parse("f10");
        Assert.Equal("F15", relative.ShiftRow(5).ToString());

        CellRange printArea = CellRange.Parse("$A$1:$F$16");
        Assert.Equal(16, printArea.RowCount);
        Assert.Equal(6, printArea.ColumnCount);
        Assert.True(printArea.Contains(CellAddress.Parse("C10")));
        Assert.False(printArea.Contains(CellAddress.Parse("G10")));
    }

    [Fact]
    public void InvoiceGoldenSample_DissectsRichTextFormulasAndMedia()
    {
        XlsxPackage pkg = XlsxPackage.Load(GetGoldenPath("01_invoice_vat.xlsx"));
        Assert.True(pkg.HasPart("xl/media/image1.png"));

        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        Assert.Single(wb.Worksheets);
        Assert.Equal("Invoice", wb.Worksheets[0].Name);

        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(wb.Worksheets[0]);

        // Cell A5 contains 3 rich-text runs with {{Customer.Name}} bolded in the middle run
        ParsedCell a5 = cells[CellAddress.Parse("A5")];
        Assert.Equal("Kính gửi / 致: {{Customer.Name}} — Bộ phận / 部門: {{Customer.Department}}", a5.RawText);
        Assert.NotNull(a5.SharedStringIndex);

        SharedStringItem richItem = wb.SharedStrings[a5.SharedStringIndex.Value];
        Assert.True(richItem.IsRichText);
        Assert.Equal(3, richItem.Runs.Count);
        Assert.Equal("{{Customer.Name}}", richItem.Runs[1].Text);
        Assert.NotNull(richItem.Runs[1].RunProperties?.Element(OpenXmlNamespaces.Main + "b"));

        // Formula cells F10 (=D10*E10) and F11 (=SUM(F10:F10)) carry template-time #VALUE! error state
        ParsedCell f10 = cells[CellAddress.Parse("F10")];
        Assert.Equal("D10*E10", f10.Formula);
        Assert.Equal(OpenXmlCellKind.Error, f10.Kind);

        ParsedCell f11 = cells[CellAddress.Parse("F11")];
        Assert.Equal("SUM(F10:F10)", f11.Formula);
    }

    [Fact]
    public void MultipageReportGoldenSample_DissectsMultilineBilingualHeadersAndAggregates()
    {
        XlsxPackage pkg = XlsxPackage.Load(GetGoldenPath("02_report_multipage.xlsx"));
        WorkbookStructure wb = WorkbookStructure.Load(pkg);

        WorksheetDescriptor sheet = wb.GetWorksheet("Report");
        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(sheet);

        Assert.Equal("工號\nEmployee ID", cells[CellAddress.Parse("A6")].RawText);
        Assert.Equal("COUNT(F7:F7)", cells[CellAddress.Parse("D8")].Formula);
        Assert.Equal("SUM(F7:F7)", cells[CellAddress.Parse("F8")].Formula);
    }

    [Fact]
    public void ImportGoldenSample_PreservesLeadingZerosSerialDatesAndNegativeDecimals_UnderVietnameseLocale()
    {
        CultureInfo previousCulture = CultureInfo.CurrentCulture;
        CultureInfo previousUiCulture = CultureInfo.CurrentUICulture;
        try
        {
            // Simulate comma-decimal server locale (vi-VN)
            CultureInfo viCulture = new("vi-VN");
            CultureInfo.CurrentCulture = viCulture;
            CultureInfo.CurrentUICulture = viCulture;

            XlsxPackage pkg = XlsxPackage.Load(GetGoldenPath("03_import_cases.xlsx"));
            WorkbookStructure wb = WorkbookStructure.Load(pkg);

            Assert.Equal(2, wb.Worksheets.Count);
            Assert.Equal("Data", wb.Worksheets[0].Name);
            Assert.Equal("Notes", wb.Worksheets[1].Name);

            Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(wb.GetWorksheet("Data"));

            // Leading zeros preserved as exact strings
            Assert.Equal("00123", cells[CellAddress.Parse("A4")].RawText);
            Assert.Equal(OpenXmlCellKind.Text, cells[CellAddress.Parse("A4")].Kind);
            Assert.Equal("0800", cells[CellAddress.Parse("D4")].RawText);

            // C4 is native Excel OADate serial -> decoded to 2026-12-01
            ParsedCell c4 = cells[CellAddress.Parse("C4")];
            Assert.Equal(OpenXmlCellKind.DateTime, c4.Kind);
            Assert.Equal(new DateTime(2026, 12, 1), c4.DateTimeValue);

            // C5 is text date "2026/12/25"
            ParsedCell c5 = cells[CellAddress.Parse("C5")];
            Assert.Equal(OpenXmlCellKind.Text, c5.Kind);
            Assert.Equal("2026/12/25", c5.RawText);

            // E7 is negative decimal -0.5 (must parse cleanly despite vi-VN comma locale!)
            ParsedCell e7 = cells[CellAddress.Parse("E7")];
            Assert.Equal(OpenXmlCellKind.Number, e7.Kind);
            Assert.Equal(-0.5d, e7.NumericValue);

            // A8 is empty
            Assert.Equal(OpenXmlCellKind.Empty, cells[CellAddress.Parse("A8")].Kind);
        }
        finally
        {
            CultureInfo.CurrentCulture = previousCulture;
            CultureInfo.CurrentUICulture = previousUiCulture;
        }
    }

    [Fact]
    public void SharedStringItem_IgnoresEastAsianPhoneticReadings_AndPreservesWhitespace()
    {
        const string xml = """
            <si xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <t xml:space="preserve"> 廠別 Factory </t>
              <rPh sb="0" eb="2"><t>ㄔㄤˇ ㄅㄧㄝˊ</t></rPh>
              <phoneticPr fontId="0" type="noConversion"/>
            </si>
            """;

        XElement el = XElement.Parse(xml);
        SharedStringItem item = SharedStringItem.ParseElement(el);

        Assert.Equal(" 廠別 Factory ", item.LogicalText);

        XElement serialized = item.ToXElement();
        XElement? tEl = serialized.Element(OpenXmlNamespaces.Main + "t");
        Assert.NotNull(tEl);
        Assert.Equal("preserve", tEl.Attribute(XNamespace.Xml + "space")?.Value);
    }

    [Theory]
    [InlineData("yyyy/mm/dd;@", true)]
    [InlineData(@"yyyy\-mm\-dd;@", true)]
    [InlineData("dd/mm/yyyy hh:mm:ss", true)]
    [InlineData("[$-409]d-mmm-yy;@", true)]
    [InlineData("#,##0.00", false)]
    [InlineData(@"0.0000_);[Red]\(0.0000\)", false)]
    [InlineData("@", false)]
    [InlineData("General", false)]
    public void StyleSheetInfo_DetectsEnterpriseDateFormatsAccurately(string formatCode, bool expectedIsDate)
    {
        Assert.Equal(expectedIsDate, StyleSheetInfo.IsDateFormatCode(formatCode));
    }

    [Fact]
    public void XlsxPackage_BlocksZipBombExceedingMaxDecompressedBytes()
    {
        using MemoryStream zipStream = new();
        using (ZipArchive archive = new(zipStream, ZipArchiveMode.Create, leaveOpen: true))
        {
            ZipArchiveEntry entry = archive.CreateEntry("xl/workbook.xml", CompressionLevel.SmallestSize);
            using Stream s = entry.Open();
            byte[] payload = new byte[64 * 1024]; // 64 KB of zeros compresses to < 200 bytes
            s.Write(payload, 0, payload.Length);
        }

        zipStream.Position = 0;
        Assert.Throws<InvalidDataException>(() => XlsxPackage.Load(zipStream, maxDecompressedBytes: 10 * 1024));
    }

    [Fact]
    public void XlsxPackage_BlocksXmlDtdAndXxePayloads()
    {
        using MemoryStream zipStream = new();
        using (ZipArchive archive = new(zipStream, ZipArchiveMode.Create, leaveOpen: true))
        {
            using (Stream ct = archive.CreateEntry("[Content_Types].xml").Open())
            {
                byte[] ctBytes = Encoding.UTF8.GetBytes("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>");
                ct.Write(ctBytes, 0, ctBytes.Length);
            }

            using (Stream wb = archive.CreateEntry("xl/workbook.xml").Open())
            {
                const string xxeXml = "<?xml version=\"1.0\"?><!DOCTYPE foo [<!ENTITY xxe \"boom\">]><workbook>&xxe;</workbook>";
                byte[] wbBytes = Encoding.UTF8.GetBytes(xxeXml);
                wb.Write(wbBytes, 0, wbBytes.Length);
            }
        }

        zipStream.Position = 0;
        XlsxPackage pkg = XlsxPackage.Load(zipStream);
        Assert.Throws<XmlException>(() => pkg.LoadPartXml("xl/workbook.xml"));
    }

    [Fact]
    public void XlsxPackage_RoundTripSave_EmitsValidVisualCheckWorkbook()
    {
        XlsxPackage pkg = XlsxPackage.Load(GetGoldenPath("01_invoice_vat.xlsx"));
        WorkbookStructure wb = WorkbookStructure.Load(pkg);

        XlsxPackage clone = pkg.Clone();
        wb.SharedStrings.SaveToPackage(clone, wb.SharedStringsPartPath);

        string visualOut = Path.Combine(GetRepoRoot(), "artifacts", "visual-check", "step1_1_roundtrip_invoice.xlsx");
        clone.Save(visualOut);

        Assert.True(File.Exists(visualOut));

        // Re-load saved file and confirm integrity
        XlsxPackage reloaded = XlsxPackage.Load(visualOut);
        WorkbookStructure reloadedWb = WorkbookStructure.Load(reloaded);
        Dictionary<CellAddress, ParsedCell> cells = reloadedWb.ReadWorksheetCells(reloadedWb.Worksheets[0]);

        Assert.Equal(
            "Kính gửi / 致: {{Customer.Name}} — Bộ phận / 部門: {{Customer.Department}}",
            cells[CellAddress.Parse("A5")].RawText);
        Assert.True(reloaded.HasPart("xl/media/image1.png"));
    }

    [Fact]
    public void WorkbookStructure_SupportsThirdPartyRootWorkbookPath_ReorderedTabs_HiddenSheets_AndInheritedCellStyles()
    {
        using MemoryStream zipStream = new();
        using (ZipArchive archive = new(zipStream, ZipArchiveMode.Create, leaveOpen: true))
        {
            static void WriteEntry(ZipArchive zip, string path, string xml)
            {
                using Stream s = zip.CreateEntry(path).Open();
                byte[] bytes = Encoding.UTF8.GetBytes(xml);
                s.Write(bytes, 0, bytes.Length);
            }

            WriteEntry(archive, "[Content_Types].xml",
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>");

            // Non-standard workbook location ("workbook.xml" at root instead of "xl/workbook.xml")
            WriteEntry(archive, "_rels/.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="workbook.xml"/>
                </Relationships>
                """);

            // Reordered tabs (First tab points to sheet2.xml) + hidden & veryHidden lookup tabs
            WriteEntry(archive, "workbook.xml", """
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets>
                    <sheet name="Summary" sheetId="2" r:id="rId2"/>
                    <sheet name="MasterLookup" sheetId="1" state="hidden" r:id="rId1"/>
                    <sheet name="InternalSecrets" sheetId="3" state="veryHidden" r:id="rId3"/>
                  </sheets>
                </workbook>
                """);

            WriteEntry(archive, "_rels/workbook.xml.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="sheets/sheet1.xml"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="sheets/sheet2.xml"/>
                  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="sheets/sheet3.xml"/>
                  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
                </Relationships>
                """);

            // Ribbon Cell Style inheritance: date format 14 defined only on <cellStyleXfs>, inherited via xfId="1"
            WriteEntry(archive, "styles.xml", """
                <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <cellStyleXfs count="2">
                    <xf numFmtId="0"/>
                    <xf numFmtId="14"/>
                  </cellStyleXfs>
                  <cellXfs count="2">
                    <xf xfId="0"/>
                    <xf xfId="1"/>
                  </cellXfs>
                </styleSheet>
                """);

            // No sharedStrings.xml at all (uses inlineStr + numeric serial date)
            WriteEntry(archive, "sheets/sheet2.xml", """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1">
                      <c r="A1" t="inlineStr"><is><t>Custom ERP Export</t></is></c>
                      <c r="B1" s="1"><v>46381</v></c>
                    </row>
                  </sheetData>
                </worksheet>
                """);

            WriteEntry(archive, "sheets/sheet1.xml",
                "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData/></worksheet>");
            WriteEntry(archive, "sheets/sheet3.xml",
                "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData/></worksheet>");
        }

        XlsxPackage pkg = XlsxPackage.Load(zipStream.ToArray());
        WorkbookStructure wb = WorkbookStructure.Load(pkg);

        Assert.Equal("workbook.xml", wb.WorkbookPartPath);
        Assert.Equal(3, wb.Worksheets.Count);
        Assert.Single(wb.VisibleWorksheets);
        Assert.Equal("Summary", wb.VisibleWorksheets[0].Name);
        Assert.Equal("sheets/sheet2.xml", wb.VisibleWorksheets[0].PartPath);
        Assert.True(wb.Worksheets[1].IsHidden);
        Assert.True(wb.Worksheets[2].IsHidden);

        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(wb.VisibleWorksheets[0]);
        Assert.Equal("Custom ERP Export", cells[CellAddress.Parse("A1")].RawText);
        Assert.Equal(OpenXmlCellKind.DateTime, cells[CellAddress.Parse("B1")].Kind);
        Assert.Equal(new DateTime(2026, 12, 25), cells[CellAddress.Parse("B1")].DateTimeValue);
    }

    [Fact]
    public void UninitializedDefaultStructs_AreSafeForDebuggersAndLogging()
    {
        CellAddress uninitAddr = default;
        Assert.False(uninitAddr.IsValid);
        Assert.Equal(string.Empty, uninitAddr.ColumnName);
        Assert.Equal(string.Empty, uninitAddr.ToString());
        Assert.Equal(string.Empty, uninitAddr.ToRelativeString());

        CellRange uninitRange = default;
        Assert.False(uninitRange.IsValid);
        Assert.Equal(0, uninitRange.RowCount);
        Assert.Equal(0, uninitRange.ColumnCount);
        Assert.Equal(string.Empty, uninitRange.ToString());
        Assert.False(uninitRange.Contains(CellAddress.Parse("A1")));
    }

    [Fact]
    public void SharedStringTable_WhenCreatedFreshOnWorkbookWithoutSst_RegistersContentTypeAndRelationship()
    {
        using MemoryStream zipStream = new();
        using (ZipArchive archive = new(zipStream, ZipArchiveMode.Create, leaveOpen: true))
        {
            static void WriteEntry(ZipArchive zip, string path, string xml)
            {
                using Stream s = zip.CreateEntry(path).Open();
                byte[] bytes = Encoding.UTF8.GetBytes(xml);
                s.Write(bytes, 0, bytes.Length);
            }

            WriteEntry(archive, "[Content_Types].xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                </Types>
                """);

            WriteEntry(archive, "_rels/.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);

            WriteEntry(archive, "xl/workbook.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets>
                    <sheet name="NumericOnly" sheetId="1" r:id="rId1"/>
                  </sheets>
                </workbook>
                """);

            WriteEntry(archive, "xl/_rels/workbook.xml.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                </Relationships>
                """);

            WriteEntry(archive, "xl/worksheets/sheet1.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                    <row r="1"><c r="A1"><v>100</v></c></row>
                  </sheetData>
                </worksheet>
                """);
        }

        XlsxPackage pkg = XlsxPackage.Load(zipStream.ToArray());
        Assert.False(pkg.HasPart("xl/sharedStrings.xml"));

        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        int sstIndex = wb.SharedStrings.GetOrAddPlainString("Xin chào SheetPdf / 歡迎");
        wb.SharedStrings.SaveToPackage(pkg, wb.SharedStringsPartPath, wb.WorkbookPartPath);

        // Point cell B1 to the newly created shared string
        XDocument sheetDoc = pkg.LoadPartXml("xl/worksheets/sheet1.xml")!;
        XNamespace ns = OpenXmlNamespaces.Main;
        sheetDoc.Root!.Element(ns + "sheetData")!.Element(ns + "row")!.Add(
            new XElement(
                ns + "c",
                new XAttribute("r", "B1"),
                new XAttribute("t", "s"),
                new XElement(ns + "v", sstIndex.ToString(CultureInfo.InvariantCulture))));
        pkg.SetPartXml("xl/worksheets/sheet1.xml", sheetDoc);

        string outPath = Path.Combine(GetRepoRoot(), "artifacts", "visual-check", "step1_1_newly_registered_sst.xlsx");
        pkg.Save(outPath);

        // Reload and verify Content_Types + workbook.xml.rels + cell text
        XlsxPackage reloaded = XlsxPackage.Load(outPath);
        WorkbookStructure reloadedWb = WorkbookStructure.Load(reloaded);
        Dictionary<CellAddress, ParsedCell> cells = reloadedWb.ReadWorksheetCells(reloadedWb.Worksheets[0]);
        Assert.Equal("Xin chào SheetPdf / 歡迎", cells[CellAddress.Parse("B1")].RawText);
    }

    [Fact]
    public void StrictOpenXmlWorkbook_AndWhitespaceOnlyCellsWithoutPreserve_AreParsedAccurately()
    {
        using MemoryStream zipStream = new();
        using (ZipArchive archive = new(zipStream, ZipArchiveMode.Create, leaveOpen: true))
        {
            static void WriteEntry(ZipArchive zip, string path, string xml)
            {
                using Stream s = zip.CreateEntry(path).Open();
                byte[] bytes = Encoding.UTF8.GetBytes(xml);
                s.Write(bytes, 0, bytes.Length);
            }

            WriteEntry(archive, "[Content_Types].xml",
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>");

            WriteEntry(archive, "_rels/.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);

            WriteEntry(archive, "xl/workbook.xml", """
                <workbook xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main"
                          xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships">
                  <sheets>
                    <sheet name="StrictSheet" sheetId="1" r:id="rId1"/>
                  </sheets>
                </workbook>
                """);

            WriteEntry(archive, "xl/_rels/workbook.xml.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                  <Relationship Id="rId2" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/sharedStrings" Target="sharedStrings.xml"/>
                  <Relationship Id="rId3" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/styles" Target="styles.xml"/>
                </Relationships>
                """);

            // Sloppy third-party <t>   </t> missing xml:space="preserve" inside Strict namespace
            WriteEntry(archive, "xl/sharedStrings.xml", """
                <sst xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main" count="2" uniqueCount="2">
                  <si><t>   </t></si>
                  <si><t>Strict Unicode Tiếng Việt</t></si>
                </sst>
                """);

            WriteEntry(archive, "xl/styles.xml", """
                <styleSheet xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main">
                  <cellXfs count="2">
                    <xf numFmtId="0"/>
                    <xf numFmtId="14" applyNumberFormat="1"/>
                  </cellXfs>
                </styleSheet>
                """);

            WriteEntry(archive, "xl/worksheets/sheet1.xml", """
                <worksheet xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main">
                  <sheetData>
                    <row r="1">
                      <c r="A1" t="s"><v>0</v></c>
                      <c r="B1" t="s"><v>1</v></c>
                      <c r="C1" t="inlineStr"><is><t>  </t></is></c>
                      <c r="D1" s="1"><v>46381</v></c>
                    </row>
                  </sheetData>
                </worksheet>
                """);
        }

        XlsxPackage pkg = XlsxPackage.Load(zipStream.ToArray());
        WorkbookStructure wb = WorkbookStructure.Load(pkg);

        Assert.Single(wb.Worksheets);
        Assert.Equal("StrictSheet", wb.Worksheets[0].Name);

        Dictionary<CellAddress, ParsedCell> cells = wb.ReadWorksheetCells(wb.Worksheets[0]);
        Assert.Equal("   ", cells[CellAddress.Parse("A1")].RawText);
        Assert.Equal("Strict Unicode Tiếng Việt", cells[CellAddress.Parse("B1")].RawText);
        Assert.Equal("  ", cells[CellAddress.Parse("C1")].RawText);
        Assert.Equal(OpenXmlCellKind.DateTime, cells[CellAddress.Parse("D1")].Kind);
        Assert.Equal(new DateTime(2026, 12, 25), cells[CellAddress.Parse("D1")].DateTimeValue);
    }
}
