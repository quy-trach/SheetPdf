using System.Globalization;
using System.IO.Compression;
using System.Text;
using SheetPdf.Bridge;
using SheetPdf.OpenXml;

namespace SheetPdf.Tests;

public sealed class ExcelStyleAndFormatTests
{
    private static readonly string GoldenDir = Path.Combine(
        AppContext.BaseDirectory,
        "..", "..", "..", "..", "..", "samples", "golden");

    [Fact]
    public void ThemeColors_MapsSpreadsheetMlIndicesAndAppliesHslTint()
    {
        using MemoryStream ms = CreateMinimalXlsx(
            stylesXml: MinimalStylesXml(
                fontsXml: """
                    <font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>
                    <font><sz val="11"/><color theme="0"/><name val="Calibri"/></font>
                    <font><sz val="11"/><color theme="4"/><name val="Calibri"/></font>
                    <font><sz val="11"/><color theme="4" tint="0.6"/><name val="Calibri"/></font>
                    <font><sz val="11"/><color theme="4" tint="-0.25"/><name val="Calibri"/></font>
                    """,
                cellXfsXml: """
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
                    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
                    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
                    <xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>
                    <xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1"/>
                    """),
            themeXml: """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Custom">
                  <a:themeElements>
                    <a:clrScheme name="Custom">
                      <a:dk1><a:sysClr val="windowText" lastClr="111111"/></a:dk1>
                      <a:lt1><a:sysClr val="window" lastClr="FAFAFA"/></a:lt1>
                      <a:dk2><a:srgbClr val="1F4E78"/></a:dk2>
                      <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
                      <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
                      <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
                      <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
                      <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
                      <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
                      <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
                      <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
                      <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
                    </a:clrScheme>
                  </a:themeElements>
                </a:theme>
                """);

        XlsxPackage pkg = XlsxPackage.Load(ms);
        ExcelStyleSheet sheet = ExcelStyleSheet.Load(WorkbookStructure.Load(pkg));

        // theme="1" -> dk1 (#111111), theme="0" -> lt1 (#FAFAFA), theme="4" -> accent1 (#4472C4)
        Assert.Equal("#111111", sheet.GetStyle(0).Font.Color.ToHex());
        Assert.Equal("#FAFAFA", sheet.GetStyle(1).Font.Color.ToHex());
        Assert.Equal("#4472C4", sheet.GetStyle(2).Font.Color.ToHex());

        // Positive tint lightens toward white; negative tint darkens toward black.
        PdfColor baseAccent = sheet.GetStyle(2).Font.Color;
        PdfColor lightened = sheet.GetStyle(3).Font.Color;
        PdfColor darkened = sheet.GetStyle(4).Font.Color;

        Assert.True(lightened.R > baseAccent.R && lightened.G > baseAccent.G && lightened.B > baseAccent.B);
        Assert.True(darkened.R < baseAccent.R && darkened.G < baseAccent.G && darkened.B < baseAccent.B);
        Assert.Equal("#B4C7E7", lightened.ToHex());
        Assert.Equal("#2F5597", darkened.ToHex());
    }

    [Fact]
    public void IndexedColors_SupportsBuiltInPaletteSystemSlotsAndCustomOverride()
    {
        // Built-in ECMA-376 legacy indexed colors: 10 = Red, 64 = System FG (Black), 65 = System BG (White)
        Assert.Equal("#FF0000", ExcelThemeColors.GetIndexedColor(10)!.Value.ToHex());
        Assert.Equal("#000000", ExcelThemeColors.GetIndexedColor(64)!.Value.ToHex());
        Assert.Equal("#FFFFFF", ExcelThemeColors.GetIndexedColor(65)!.Value.ToHex());

        using MemoryStream ms = CreateMinimalXlsx(
            stylesXml: """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <fonts count="2">
                    <font><sz val="11"/><color indexed="0"/><name val="Arial"/></font>
                    <font><sz val="11"/><color indexed="1"/><name val="Arial"/></font>
                  </fonts>
                  <fills count="2">
                    <fill><patternFill patternType="none"/></fill>
                    <fill><patternFill patternType="solid"><fgColor indexed="1"/><bgColor indexed="64"/></patternFill></fill>
                  </fills>
                  <borders count="1"><border><left/><right/><top/><bottom/></border></borders>
                  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
                  <cellXfs count="2">
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
                    <xf numFmtId="0" fontId="1" fillId="1" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
                  </cellXfs>
                  <colors>
                    <indexedColors>
                      <rgbColor rgb="FF123456"/>
                      <rgbColor rgb="FFABCDEF"/>
                    </indexedColors>
                  </colors>
                </styleSheet>
                """);

        ExcelStyleSheet sheet = ExcelStyleSheet.Load(WorkbookStructure.Load(XlsxPackage.Load(ms)));
        Assert.Equal("#123456", sheet.GetStyle(0).Font.Color.ToHex());
        Assert.Equal("#ABCDEF", sheet.GetStyle(1).Font.Color.ToHex());
        Assert.Equal("#ABCDEF", sheet.GetStyle(1).FillColor!.Value.ToHex());
    }

    [Fact]
    public void StyleSheet_ResolvesInheritanceBordersPatternsAndAlignment()
    {
        using MemoryStream ms = CreateMinimalXlsx(
            stylesXml: """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <numFmts count="1">
                    <numFmt numFmtId="165" formatCode="#,##0.00"/>
                  </numFmts>
                  <fonts count="2">
                    <font><sz val="10"/><name val="Calibri"/><color rgb="FF222222"/></font>
                    <font><b/><i/><u/><strike/><sz val="13"/><name val="Times New Roman"/><color rgb="FF1F4E78"/></font>
                  </fonts>
                  <fills count="4">
                    <fill><patternFill patternType="none"/></fill>
                    <fill><patternFill patternType="gray125"/></fill>
                    <fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/><bgColor indexed="64"/></patternFill></fill>
                    <fill><patternFill patternType="mediumGray"><fgColor rgb="FF000000"/><bgColor rgb="FFFFFFFF"/></patternFill></fill>
                  </fills>
                  <borders count="2">
                    <border><left/><right/><top/><bottom/></border>
                    <border>
                      <left style="thin"><color rgb="FF333333"/></left>
                      <right style="dashed"><color indexed="64"/></right>
                      <top style="medium"><color theme="4"/></top>
                      <bottom style="double"><color auto="1"/></bottom>
                    </border>
                  </borders>
                  <cellStyleXfs count="2">
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                    <xf numFmtId="165" fontId="1" fillId="2" borderId="1">
                      <alignment horizontal="right" vertical="center" wrapText="1" indent="2"/>
                    </xf>
                  </cellStyleXfs>
                  <cellXfs count="4">
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="1" applyNumberFormat="0" applyFont="0" applyFill="0" applyBorder="0" applyAlignment="0"/>
                    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="1" applyFont="1" applyFill="1" applyAlignment="1">
                      <alignment horizontal="center" shrinkToFit="1" textRotation="90"/>
                    </xf>
                    <xf numFmtId="0" fontId="1" fillId="1" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
                  </cellXfs>
                </styleSheet>
                """);

        ExcelStyleSheet sheet = ExcelStyleSheet.Load(WorkbookStructure.Load(XlsxPackage.Load(ms)));

        // Style 1 inherits everything from cellStyleXfs[1] when apply*="0"
        ExcelCellStyle inherited = sheet.GetStyle(1);
        Assert.Equal(165, inherited.NumberFormatId);
        Assert.Equal("#,##0.00", inherited.NumberFormatCode);
        Assert.Equal("Times New Roman", inherited.Font.Name);
        Assert.Equal(13.0, inherited.Font.SizePoints);
        Assert.True(inherited.Font.Bold);
        Assert.True(inherited.Font.Italic);
        Assert.True(inherited.Font.Underline);
        Assert.True(inherited.Font.Strikethrough);
        Assert.Equal("#1F4E78", inherited.Font.Color.ToHex());
        Assert.Equal("#D9E1F2", inherited.FillColor!.Value.ToHex());
        Assert.Equal(ExcelBorderStyle.Thin, inherited.Border.Left.Style);
        Assert.Equal("#333333", inherited.Border.Left.Color.ToHex());
        Assert.Equal(ExcelBorderStyle.Dashed, inherited.Border.Right.Style);
        Assert.Equal(PdfLineStyle.Dashed, inherited.Border.Right.GetPdfLineStyle());
        Assert.Equal(ExcelBorderStyle.Medium, inherited.Border.Top.Style);
        Assert.Equal(1.0, inherited.Border.Top.GetLineWidthPoints());
        Assert.Equal("#4472C4", inherited.Border.Top.Color.ToHex());
        Assert.Equal(ExcelBorderStyle.Double, inherited.Border.Bottom.Style);
        Assert.True(inherited.Border.Bottom.IsDouble);
        Assert.Equal(PdfColor.Black, inherited.Border.Bottom.Color);
        Assert.Equal(ExcelHorizontalAlignment.Right, inherited.Alignment.Horizontal);
        Assert.Equal(ExcelVerticalAlignment.Center, inherited.Alignment.Vertical);
        Assert.True(inherited.Alignment.WrapText);
        Assert.Equal(2, inherited.Alignment.Indent);

        // Style 2 overrides font, fill (50% mediumGray -> #808080), and horizontal alignment while inheriting wrapText/vertical
        ExcelCellStyle overridden = sheet.GetStyle(2);
        Assert.Equal("Calibri", overridden.Font.Name);
        Assert.False(overridden.Font.Bold);
        Assert.Equal("#808080", overridden.FillColor!.Value.ToHex());
        Assert.Equal(ExcelHorizontalAlignment.Center, overridden.Alignment.Horizontal);
        Assert.Equal(ExcelVerticalAlignment.Center, overridden.Alignment.Vertical);
        Assert.True(overridden.Alignment.WrapText);
        Assert.True(overridden.Alignment.ShrinkToFit);
        Assert.Equal(90, overridden.Alignment.TextRotation);

        // Out-of-range style index gracefully falls back to DefaultStyle
        Assert.Equal(sheet.DefaultStyle, sheet.GetStyle(999));
    }

    [Fact]
    public void ValueFormatter_FormatsNumbersCurrenciesAccountingAndConditionals()
    {
        // General
        Assert.Equal("1234.5", ExcelValueFormatter.FormatNumeric(1234.5, "General").Text);
        Assert.Equal("0", ExcelValueFormatter.FormatNumeric(0, "General").Text);

        // Thousands & decimals & percentages
        Assert.Equal("1,500,000", ExcelValueFormatter.FormatNumeric(1500000, "#,##0").Text);
        Assert.Equal("1,500,000.50", ExcelValueFormatter.FormatNumeric(1500000.5, "#,##0.00").Text);
        Assert.Equal("12.50%", ExcelValueFormatter.FormatNumeric(0.125, "0.00%").Text);
        Assert.Equal("1,500K", ExcelValueFormatter.FormatNumeric(1_500_000, "#,##0,\"K\"").Text);

        // Bracket currency + LCID stripping
        Assert.Equal("₫1,250,000", ExcelValueFormatter.FormatNumeric(1250000, "[$₫-42A]#,##0").Text);
        Assert.Equal("NT$25,000", ExcelValueFormatter.FormatNumeric(25000, "[$NT$-404]#,##0").Text);

        // Accounting 4-section format with Red negative and dash zero
        const string accounting = "_($* #,##0_);[Red]_($* (#,##0);_($* \"-\"_);_(@_)";
        FormattedCellDisplay pos = ExcelValueFormatter.FormatNumeric(2450, accounting);
        Assert.Equal("$ 2,450", pos.Text);
        Assert.Null(pos.ColorOverride);

        FormattedCellDisplay neg = ExcelValueFormatter.FormatNumeric(-2450, accounting);
        Assert.Equal("$ (2,450)", neg.Text);
        Assert.Equal(PdfColor.Red, neg.ColorOverride);

        FormattedCellDisplay zero = ExcelValueFormatter.FormatNumeric(0, accounting);
        Assert.Equal("$ -", zero.Text);

        // Conditional sections without double minus
        FormattedCellDisplay condMinus = ExcelValueFormatter.FormatNumeric(-42, "[<0][Red]-#,##0;#,##0");
        Assert.Equal("-42", condMinus.Text);
        Assert.Equal(PdfColor.Red, condMinus.ColorOverride);

        FormattedCellDisplay condPlain = ExcelValueFormatter.FormatNumeric(-42, "[<0][Blue]#,##0;#,##0");
        Assert.Equal("-42", condPlain.Text);
        Assert.Equal(PdfColor.Blue, condPlain.ColorOverride);

        FormattedCellDisplay condParens = ExcelValueFormatter.FormatNumeric(-42, "[<0][Red](#,##0);#,##0");
        Assert.Equal("(42)", condParens.Text);
        Assert.Equal(PdfColor.Red, condParens.ColorOverride);

        // Text formatting section
        FormattedCellDisplay txt = ExcelValueFormatter.FormatText("INV-001", "#,##0;(#,##0);\"-\";[Blue]\"No: \"@");
        Assert.Equal("No: INV-001", txt.Text);
        Assert.Equal(PdfColor.Blue, txt.ColorOverride);

        // Vietnamese culture separator support
        CultureInfo vi = CultureInfo.GetCultureInfo("vi-VN");
        Assert.Equal("1.500.000,50", ExcelValueFormatter.FormatNumeric(1500000.5, "#,##0.00", culture: vi).Text);
    }

    [Fact]
    public void ValueFormatter_FormatsDatesTimesAndAmbiguousMonthVsMinute()
    {
        double serial = new DateTime(2025, 12, 5, 14, 7, 9).ToOADate();

        Assert.Equal("05/12/2025", ExcelValueFormatter.FormatNumeric(serial, "dd/mm/yyyy", isDateStyle: true).Text);
        Assert.Equal("2025/12/05", ExcelValueFormatter.FormatNumeric(serial, "yyyy/mm/dd", isDateStyle: true).Text);
        Assert.Equal("2025-12-05 14:07:09", ExcelValueFormatter.FormatNumeric(serial, "yyyy-mm-dd hh:mm:ss", isDateStyle: true).Text);
        Assert.Equal("02:07 PM", ExcelValueFormatter.FormatNumeric(serial, "hh:mm AM/PM", isDateStyle: true).Text);
        Assert.Equal("07:09", ExcelValueFormatter.FormatNumeric(serial, "mm:ss", isDateStyle: true).Text);

        // Elapsed hours [h]:mm:ss (1.5 days + 30 minutes = 36:30:00)
        double elapsedSerial = 1.5 + (30.0 / 1440.0);
        Assert.Equal("36:30:00", ExcelValueFormatter.FormatNumeric(elapsedSerial, "[h]:mm:ss", isDateStyle: true).Text);
    }

    [Fact]
    public void AuditEdgeCases_BuiltInAccountingIds_NumericWithTextFormat_BareLiteralE_AndQuotedConditionals()
    {
        // Built-in Excel toolbar Accounting/Comma formats 41..44
        string fmt43 = ExcelStyleSheet.GetBuiltInNumberFormatCode(43);
        string fmt44 = ExcelStyleSheet.GetBuiltInNumberFormatCode(44);
        Assert.Equal("1,250.50", ExcelValueFormatter.FormatNumeric(1250.5, fmt43).Text);
        Assert.Equal("(1,250.50)", ExcelValueFormatter.FormatNumeric(-1250.5, fmt43).Text);
        Assert.Equal("-", ExcelValueFormatter.FormatNumeric(0, fmt43).Text);
        Assert.Equal("$ 1,250.50", ExcelValueFormatter.FormatNumeric(1250.5, fmt44).Text);

        // Numeric cell formatted with '@' (numFmtId=49) must display the number, not literal '@'
        Assert.Equal("12345", ExcelValueFormatter.FormatNumeric(12345, "@").Text);
        Assert.Equal("EMP-12345", ExcelValueFormatter.FormatNumeric(12345, "\"EMP-\"@").Text);

        // Bare literal 'E' without '+'/'-' must not trigger .NET scientific format specifier
        Assert.Equal("E005", ExcelValueFormatter.FormatNumeric(5, "E000").Text);
        Assert.Equal("1.23E+03", ExcelValueFormatter.FormatNumeric(1234, "0.00E+00").Text);

        // Quoted "[<0]" literal must not be misread as a conditional section
        Assert.Equal("[<0] 50", ExcelValueFormatter.FormatNumeric(50, "\"[<0] \"#,##0").Text);

        // Sub-second rounding for hh:mm:ss without fractional-second token
        double nearNoon = new DateTime(2025, 6, 1, 11, 59, 59, 900).ToOADate();
        Assert.Equal("12:00:00", ExcelValueFormatter.FormatNumeric(nearNoon, "hh:mm:ss", isDateStyle: true).Text);
        Assert.Equal("11:59:59.9", ExcelValueFormatter.FormatNumeric(nearNoon, "hh:mm:ss.0", isDateStyle: true).Text);
    }

    [Fact]
    public void GoldenSamples_ResolveRealStylesColorsAndFormattedDisplayValues()
    {
        // Golden Sample 01: VAT Invoice
        string invoicePath = Path.Combine(GoldenDir, "01_invoice_vat.xlsx");
        WorkbookStructure invoiceWb = WorkbookStructure.Load(XlsxPackage.Load(invoicePath));
        ExcelStyleSheet invoiceStyles = ExcelStyleSheet.Load(invoiceWb);

        Assert.Equal(17, invoiceStyles.StyleCount);
        Assert.Equal("#000000", invoiceStyles.ThemeColors.GetThemeColor(1).ToHex()); // dk1
        Assert.Equal("#FFFFFF", invoiceStyles.ThemeColors.GetThemeColor(0).ToHex()); // lt1

        // Style 3: Title Times New Roman 16pt Bold centered
        ExcelCellStyle titleStyle = invoiceStyles.GetStyle(3);
        Assert.Equal("Times New Roman", titleStyle.Font.Name);
        Assert.Equal(16.0, titleStyle.Font.SizePoints);
        Assert.True(titleStyle.Font.Bold);
        Assert.Equal(ExcelHorizontalAlignment.Center, titleStyle.Alignment.Horizontal);
        Assert.Equal(ExcelVerticalAlignment.Center, titleStyle.Alignment.Vertical);

        // Style 8: Table Header with #DDEBF7 fill, thin borders, wrapText
        ExcelCellStyle headerStyle = invoiceStyles.GetStyle(8);
        Assert.Equal("#DDEBF7", headerStyle.FillColor!.Value.ToHex());
        Assert.True(headerStyle.Font.Bold);
        Assert.True(headerStyle.Alignment.WrapText);
        Assert.Equal(ExcelBorderStyle.Thin, headerStyle.Border.Top.Style);
        Assert.Equal(ExcelBorderStyle.Thin, headerStyle.Border.Bottom.Style);

        // Style 6: dd/mm/yyyy date style; Style 13: #,##0 + #FFF2CC total row
        Assert.True(invoiceStyles.GetStyle(6).IsDateFormat);
        Assert.Equal("dd/mm/yyyy", invoiceStyles.GetStyle(6).NumberFormatCode);
        Assert.Equal("#FFF2CC", invoiceStyles.GetStyle(13).FillColor!.Value.ToHex());
        Assert.Equal("#,##0", invoiceStyles.GetStyle(13).NumberFormatCode);

        // Golden Sample 02: Multi-page Bilingual Report
        string reportPath = Path.Combine(GoldenDir, "02_report_multipage.xlsx");
        WorkbookStructure reportWb = WorkbookStructure.Load(XlsxPackage.Load(reportPath));
        ExcelStyleSheet reportStyles = ExcelStyleSheet.Load(reportWb);

        Assert.Equal(14, reportStyles.StyleCount);
        // Style 5: Green table header #92D050, bold, centered, wrapText, thin border
        ExcelCellStyle reportHeader = reportStyles.GetStyle(5);
        Assert.Equal("#92D050", reportHeader.FillColor!.Value.ToHex());
        Assert.True(reportHeader.Font.Bold);
        Assert.True(reportHeader.Alignment.WrapText);

        // Style 7: yyyy/mm/dd date; Style 10: Yellow total row #FFF2CC with medium border
        Assert.Equal("yyyy/mm/dd", reportStyles.GetStyle(7).NumberFormatCode);
        Assert.Equal("#FFF2CC", reportStyles.GetStyle(10).FillColor!.Value.ToHex());
        Assert.Equal(ExcelBorderStyle.Medium, reportStyles.GetStyle(10).Border.Bottom.Style);

        // Format a real parsed cell from 01_invoice_vat.xlsx using ExcelValueFormatter
        Dictionary<CellAddress, ParsedCell> invoiceCells = invoiceWb.ReadWorksheetCells(invoiceWb.GetWorksheet());
        Assert.NotEmpty(invoiceCells);
        foreach (ParsedCell cell in invoiceCells.Values)
        {
            ExcelCellStyle style = invoiceStyles.GetStyle(cell.StyleIndex);
            FormattedCellDisplay display = ExcelValueFormatter.FormatCell(cell, style);
            Assert.NotNull(display.Text);
        }
    }

    private static string MinimalStylesXml(string fontsXml, string cellXfsXml) =>
        $"""
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <fonts>{fontsXml}</fonts>
          <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
          <borders count="1"><border><left/><right/><top/><bottom/></border></borders>
          <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
          <cellXfs>{cellXfsXml}</cellXfs>
        </styleSheet>
        """;

    private static MemoryStream CreateMinimalXlsx(string stylesXml, string? themeXml = null)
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
                  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
                </Types>
                """);

            WriteZipEntry(zip, "_rels/.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);

            string themeRel = themeXml is not null
                ? """<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>"""
                : string.Empty;

            WriteZipEntry(zip, "xl/_rels/workbook.xml.rels", $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
                  {themeRel}
                </Relationships>
                """);

            WriteZipEntry(zip, "xl/workbook.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
                </workbook>
                """);

            WriteZipEntry(zip, "xl/worksheets/sheet1.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData/>
                </worksheet>
                """);

            WriteZipEntry(zip, "xl/styles.xml", stylesXml);

            if (themeXml is not null)
            {
                WriteZipEntry(zip, "xl/theme/theme1.xml", themeXml);
            }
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
