using System.Diagnostics;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using SheetPdf.Bridge;
using SheetPdf.OpenXml;

namespace SheetPdf.Tests;

public sealed class DynamicExcelFeaturesTests
{
    private static readonly string RepoRoot = Path.GetFullPath(
        Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", ".."));

    private static readonly string GoldenDir = Path.Combine(RepoRoot, "samples", "golden");

    [Fact]
    public void SetCell_WithDynamicStyles_WritesFillsBordersFontsAndNumberFormatsCleanly()
    {
        string templatePath = Path.Combine(GoldenDir, "02_report_multipage.xlsx");

        CellStyle groupLabelStyle = new()
        {
            Bold = true,
            FontColor = new PdfColor(0, 0, 255)
        };

        CellStyle greenHeaderStyle = new CellStyle
        {
            BackgroundColor = new PdfColor(226, 239, 218),
            Bold = true,
            HorizontalAlignment = CellHorizontalAlignment.Center,
            VerticalAlignment = CellVerticalAlignment.Center
        }.WithAllBorders();

        CellStyle yellowHeaderStyle = new CellStyle
        {
            BackgroundColor = new PdfColor(255, 242, 204),
            WrapText = true
        }.WithAllBorders(CellBorderStyle.Medium, new PdfColor(64, 64, 64));

        CellStyle decimalStyle = new()
        {
            NumberFormat = "#,##0.00000"
        };

        CellStyle amountStyle = new()
        {
            NumberFormat = "#,##0"
        };

        byte[] xlsxBytes = SheetTemplate.Render(templatePath, new { PrintBy = "Tester", Items = Array.Empty<object>() })
            .SetCell(4, 12, "Metric Group A", groupLabelStyle)
            .SetCell(5, 12, "Rate A", greenHeaderStyle)
            .SetCell(5, 13, "Amount B", yellowHeaderStyle)
            .SetCell(6, 12, 27.5m, decimalStyle)
            .SetCell(6, 13, 12_345_678m, amountStyle)
            .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(xlsxBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        ExcelStyleSheet styleSheet = ExcelStyleSheet.Load(pkg);

        XDocument sheetDoc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(sheetDoc.Root!);

        int styleL4 = GetCellStyleIndex(sheetDoc, ns, "L4");
        int styleL5 = GetCellStyleIndex(sheetDoc, ns, "L5");
        int styleM5 = GetCellStyleIndex(sheetDoc, ns, "M5");
        int styleL6 = GetCellStyleIndex(sheetDoc, ns, "L6");
        int styleM6 = GetCellStyleIndex(sheetDoc, ns, "M6");

        Assert.True(styleL4 > 0);
        Assert.True(styleL5 > 0);
        Assert.True(styleM5 > 0);
        Assert.True(styleL6 > 0);
        Assert.True(styleM6 > 0);

        // Verify via Bridge ExcelStyleSheet parser (proves OOXML compliance + PDF parity)
        ExcelCellStyle resolvedL4 = styleSheet.GetStyle(styleL4);
        Assert.True(resolvedL4.Font.Bold);
        Assert.Equal(new PdfColor(0, 0, 255), resolvedL4.Font.Color);

        ExcelCellStyle resolvedL5 = styleSheet.GetStyle(styleL5);
        Assert.Equal(new PdfColor(226, 239, 218), resolvedL5.FillColor);
        Assert.True(resolvedL5.Font.Bold);
        Assert.Equal(ExcelHorizontalAlignment.Center, resolvedL5.Alignment.Horizontal);
        Assert.Equal(ExcelVerticalAlignment.Center, resolvedL5.Alignment.Vertical);
        Assert.Equal(ExcelBorderStyle.Thin, resolvedL5.Border.Left.Style);
        Assert.Equal(ExcelBorderStyle.Thin, resolvedL5.Border.Right.Style);
        Assert.Equal(ExcelBorderStyle.Thin, resolvedL5.Border.Top.Style);
        Assert.Equal(ExcelBorderStyle.Thin, resolvedL5.Border.Bottom.Style);

        ExcelCellStyle resolvedM5 = styleSheet.GetStyle(styleM5);
        Assert.Equal(new PdfColor(255, 242, 204), resolvedM5.FillColor);
        Assert.True(resolvedM5.Alignment.WrapText);
        Assert.Equal(ExcelBorderStyle.Medium, resolvedM5.Border.Top.Style);
        Assert.Equal(new PdfColor(64, 64, 64), resolvedM5.Border.Top.Color);

        ExcelCellStyle resolvedL6 = styleSheet.GetStyle(styleL6);
        Assert.Equal("#,##0.00000", resolvedL6.NumberFormatCode);

        ExcelCellStyle resolvedM6 = styleSheet.GetStyle(styleM6);
        Assert.Equal(3, resolvedM6.NumberFormatId);

        // Verify exact numeric values in XML
        Assert.Equal("27.5", GetCellRawValue(sheetDoc, ns, "L6"));
        Assert.Equal("12345678", GetCellRawValue(sheetDoc, ns, "M6"));
    }

    [Fact]
    public void SetCell_StyleDeduplication_NeverBloatsStylesXmlAcrossThousandsOfCells()
    {
        string templatePath = Path.Combine(GoldenDir, "02_report_multipage.xlsx");
        XlsxPackage originalPkg = XlsxPackage.Load(templatePath);
        int baseXfCount = StyleSheetInfo.Load(originalPkg).CellStyleCount;

        RenderedWorkbook wb = SheetTemplate.Render(templatePath, new { Items = Array.Empty<object>() });

        // Deliberately allocate brand-new CellStyle record instances on every iteration
        for (int r = 10; r < 110; r++)
        {
            for (int c = 12; c < 32; c++)
            {
                CellStyle style = (c % 2 == 0)
                    ? new CellStyle { BackgroundColor = new PdfColor(226, 239, 218), NumberFormat = "#,##0.00000" }.WithAllBorders()
                    : new CellStyle { BackgroundColor = new PdfColor(255, 242, 204), NumberFormat = "#,##0" }.WithAllBorders();

                wb.SetCell(r, c, (decimal)(r * c), style);
            }
        }

        byte[] xlsxBytes = wb.ToExcelBytes();
        XlsxPackage outPkg = XlsxPackage.Load(xlsxBytes);
        int finalXfCount = StyleSheetInfo.Load(outPkg).CellStyleCount;

        // 2,000 styled cells must produce exactly 2 new cellXfs
        Assert.Equal(baseXfCount + 2, finalXfCount);
    }

    [Fact]
    public void SetCell_MergesDynamicStyleOverExistingTemplateStyle_AndPreservesWhenNull()
    {
        string templatePath = Path.Combine(GoldenDir, "01_invoice_vat.xlsx");
        XlsxPackage origPkg = XlsxPackage.Load(templatePath);
        WorkbookStructure origWb = WorkbookStructure.Load(origPkg);
        XDocument origDoc = origPkg.LoadPartXml(origWb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(origDoc.Root!);

        int origB2Style = GetCellStyleIndex(origDoc, ns, "B2");
        ExcelCellStyle origB2Resolved = ExcelStyleSheet.Load(origPkg).GetStyle(origB2Style);

        // Update B2 without style -> must keep exact original style index; update C2 with only fill -> must merge over C2 base style
        int origC2Style = GetCellStyleIndex(origDoc, ns, "C2");
        ExcelCellStyle origC2Resolved = ExcelStyleSheet.Load(origPkg).GetStyle(origC2Style);

        byte[] xlsxBytes = SheetTemplate.Render(templatePath, new { InvoiceNo = "INV-1", Items = Array.Empty<object>() })
            .SetCell("B2", "Preserved Style Value")
            .SetCell(CellAddress.Parse("C2"), "Merged Fill Value", new CellStyle { BackgroundColor = new PdfColor(220, 240, 255) })
            .ToExcelBytes();

        XlsxPackage outPkg = XlsxPackage.Load(xlsxBytes);
        XDocument outDoc = outPkg.LoadPartXml(origWb.GetWorksheet().PartPath)!;
        ExcelStyleSheet outStyles = ExcelStyleSheet.Load(outPkg);

        Assert.Equal(origB2Style, GetCellStyleIndex(outDoc, ns, "B2"));

        int mergedC2Idx = GetCellStyleIndex(outDoc, ns, "C2");
        ExcelCellStyle mergedC2 = outStyles.GetStyle(mergedC2Idx);
        Assert.Equal(new PdfColor(220, 240, 255), mergedC2.FillColor);
        Assert.Equal(origC2Resolved.Font.Name, mergedC2.Font.Name);
        Assert.Equal(origC2Resolved.Font.SizePoints, mergedC2.Font.SizePoints);
        Assert.Equal(origB2Resolved.Font.Name, outStyles.GetStyle(GetCellStyleIndex(outDoc, ns, "B2")).Font.Name);
    }

    [Fact]
    public void SetRangeStyle_AppliesBordersAndFill_PreservingExistingValuesAndFormulas()
    {
        string templatePath = Path.Combine(GoldenDir, "01_invoice_vat.xlsx");
        var model = new
        {
            InvoiceNo = "INV-RANGE-01",
            IssuedDate = new DateTime(2026, 12, 29),
            Items = new[]
            {
                new { Description = "Item A", Unit = "Pcs", Qty = 2, UnitPrice = 100_000m },
                new { Description = "Item B", Unit = "Pcs", Qty = 3, UnitPrice = 200_000m }
            }
        };

        CellStyle boxStyle = new CellStyle
        {
            BackgroundColor = new PdfColor(245, 248, 255)
        }.WithAllBorders();

        byte[] xlsxBytes = SheetTemplate.Render(templatePath, model)
            .SetCell("H1", "Extra Header")
            .SetCell("H2", 999m)
            .SetRangeStyle("H1:I3", boxStyle)
            .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(xlsxBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);
        ExcelStyleSheet styles = ExcelStyleSheet.Load(pkg);

        // Values preserved
        Assert.Equal("Extra Header", GetCellStringValue(doc, ns, "H1", wb.SharedStrings));
        Assert.Equal("999", GetCellRawValue(doc, ns, "H2"));

        // Styles applied to populated AND blank cells in range H1:I3
        foreach (string addr in new[] { "H1", "I1", "H2", "I2", "H3", "I3" })
        {
            ExcelCellStyle st = styles.GetStyle(GetCellStyleIndex(doc, ns, addr));
            Assert.Equal(new PdfColor(245, 248, 255), st.FillColor);
            Assert.Equal(ExcelBorderStyle.Thin, st.Border.Left.Style);
            Assert.Equal(ExcelBorderStyle.Thin, st.Border.Bottom.Style);
        }
    }

    [Fact]
    public void SetCell_DateTimeWithDynamicStyle_AutoAppliesDateFormatWhilePreservingColorAndBorder()
    {
        string templatePath = Path.Combine(GoldenDir, "02_report_multipage.xlsx");
        DateTime dt = new(2026, 12, 29);

        CellStyle fillBorder = new CellStyle
        {
            BackgroundColor = new PdfColor(235, 245, 255)
        }.WithAllBorders();

        CellStyle customDateStyle = new CellStyle
        {
            BackgroundColor = new PdfColor(255, 245, 230),
            NumberFormat = "yyyy/mm/dd"
        }.WithAllBorders();

        byte[] xlsxBytes = SheetTemplate.Render(templatePath, new { Items = Array.Empty<object>() })
            .SetCell("M2", dt).SetCellStyle("M2", fillBorder)
            .SetCell(2, 14, dt, customDateStyle)
            .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(xlsxBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);
        ExcelStyleSheet styles = ExcelStyleSheet.Load(pkg);

        ExcelCellStyle m2Style = styles.GetStyle(GetCellStyleIndex(doc, ns, "M2"));
        Assert.True(m2Style.IsDateFormat);
        Assert.Equal(14, m2Style.NumberFormatId);
        Assert.Equal(new PdfColor(235, 245, 255), m2Style.FillColor);
        Assert.Equal(ExcelBorderStyle.Thin, m2Style.Border.Top.Style);

        ExcelCellStyle n2Style = styles.GetStyle(GetCellStyleIndex(doc, ns, "N2"));
        Assert.True(n2Style.IsDateFormat);
        Assert.Equal("yyyy/mm/dd", n2Style.NumberFormatCode);
        Assert.Equal(new PdfColor(255, 245, 230), n2Style.FillColor);
    }

    [Fact]
    public void AutoFitColumns_FitsLongTextCjkFormattedNumbers_AndIgnoresHorizontalMerges()
    {
        string templatePath = Path.Combine(GoldenDir, "02_report_multipage.xlsx");

        CellStyle decimalStyle = new() { NumberFormat = "#,##0.00000" };
        CellStyle amountStyle = new() { NumberFormat = "#,##0" };

        byte[] xlsxBytes = SheetTemplate.Render(templatePath, new { Items = Array.Empty<object>() })
            .SetCell("L5", "A01 - Very Long Dynamic Column Header Description")
            .SetCell("M5", "部門名稱 / Phòng ban Kỹ thuật")
            .SetCell("N5", "Qty")
            .SetCell(6, 14, 0m, decimalStyle)
            .SetCell("O5", "Amt")
            .SetCell(6, 15, 123_456_789m, amountStyle)
            .AutoFitColumns(minWidth: 8.0, maxWidth: 160.0)
            .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(xlsxBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);

        // <cols> must appear strictly before <sheetData> per ISO/IEC 29500-1
        List<string> childOrder = doc.Root!.Elements().Select(e => e.Name.LocalName).ToList();
        int colsIdx = childOrder.IndexOf("cols");
        int sheetDataIdx = childOrder.IndexOf("sheetData");
        Assert.True(colsIdx >= 0 && colsIdx < sheetDataIdx, "<cols> must precede <sheetData>.");

        Dictionary<int, double> widths = ReadColumnWidths(doc.Root!, ns);

        // Col L (12): long header (~49 chars + padding)
        Assert.True(widths[12] >= 45.0, $"Expected col L width >= 45, got {widths[12]}");
        // Col M (13): CJK + Vietnamese header
        Assert.True(widths[13] >= 30.0, $"Expected col M width >= 30, got {widths[13]}");
        // Col N (14): formatted "0.00000" (~7 chars + padding >= 10)
        Assert.True(widths[14] >= 10.0, $"Expected col N width >= 10 for 0.00000, got {widths[14]}");
        // Col O (15): formatted "123,456,789" (~11 chars + padding >= 14)
        Assert.True(widths[15] >= 14.0, $"Expected col O width >= 14 for 123,456,789, got {widths[15]}");

        // Verify <col> min attributes are strictly sorted ascending and non-overlapping
        int prevMax = 0;
        foreach (XElement colEl in doc.Root!.Element(ns + "cols")!.Elements(ns + "col"))
        {
            int min = int.Parse(colEl.Attribute("min")!.Value, CultureInfo.InvariantCulture);
            int max = int.Parse(colEl.Attribute("max")!.Value, CultureInfo.InvariantCulture);
            Assert.True(min > prevMax, $"Overlapping or unsorted <col> range: min={min}, prevMax={prevMax}");
            Assert.True(max >= min);
            prevMax = max;
        }
    }

    [Fact]
    public void AutoFitRows_ExpandsMultiLineAndWrappedCells_WhilePreservingTallerTemplateRows()
    {
        string templatePath = Path.Combine(GoldenDir, "02_report_multipage.xlsx");
        string nineLines = string.Join("\n", Enumerable.Range(1, 9).Select(i => $"Group {i:D2} - Label"));

        byte[] xlsxBytes = SheetTemplate.Render(templatePath, new { Items = Array.Empty<object>() })
            .SetCell("I2", nineLines).SetCellStyle("I2", new CellStyle { WrapText = true })
            .SetRowHeight(3, 60.0)
            .SetCell("A3", "Short")
            .AutoFitColumns()
            .AutoFitRows()
            .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(xlsxBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);

        double row2Height = GetRowHeight(doc, ns, 2);
        double row3Height = GetRowHeight(doc, ns, 3);

        Assert.True(row2Height >= 125.0, $"Expected 9-line row 2 height >= 125pt, got {row2Height}");
        Assert.Equal(60.0, row3Height, precision: 2);
    }

    [Fact]
    public void ReplaceText_AfterSetCell_UpdatesPatchedSharedStringCells()
    {
        string templatePath = Path.Combine(GoldenDir, "02_report_multipage.xlsx");

        byte[] xlsxBytes = SheetTemplate.Render(templatePath, new { Items = Array.Empty<object>() })
            .SetCell("M5", "Plant XXX - Period YYYY/MM")
            .ReplaceText("XXX", "HCM-01")
            .ReplaceText("YYYY/MM", "2026/12")
            .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(xlsxBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);

        Assert.Equal("Plant HCM-01 - Period 2026/12", GetCellStringValue(doc, ns, "M5", wb.SharedStrings));
    }

    [Fact]
    public void UnifiedPipeline_DynamicStyledAndAutoFittedWorkbook_ExportsValidExcelAndPdf()
    {
        string templatePath = Path.Combine(GoldenDir, "02_report_multipage.xlsx");
        FontRegistry fonts = new FontRegistry().UseSystemFonts();

        CellStyle headerStyle = new CellStyle
        {
            BackgroundColor = new PdfColor(226, 239, 218),
            Bold = true,
            HorizontalAlignment = CellHorizontalAlignment.Center
        }.WithAllBorders();

        CellStyle moneyStyle = new CellStyle
        {
            NumberFormat = "#,##0",
            HorizontalAlignment = CellHorizontalAlignment.Right
        }.WithAllBorders();

        RenderedWorkbook rendered = SheetTemplate.Render(templatePath, new
        {
            PrintDate = new DateTime(2026, 12, 29),
            PrintBy = "Tester",
            Items = new[]
            {
                new { EmployeeId = "0001", FullName = "Nguyễn Văn An", Department = "Kỹ thuật", WorkDate = new DateTime(2026, 12, 1), Note = "OK", Amount = 1_500_000m },
                new { EmployeeId = "0002", FullName = "Trần Thị Bình", Department = "Kế toán", WorkDate = new DateTime(2026, 12, 2), Note = "OK", Amount = 2_250_000m }
            }
        });

        rendered
            .SetCell(5, 8, "Bonus", headerStyle)
            .SetCell(6, 8, 500_000m, moneyStyle)
            .SetCell(7, 8, 750_000m, moneyStyle)
            .AutoFitColumns()
            .AutoFitRows();

        byte[] xlsxBytes = rendered.ToExcelBytes();
        PdfDocument pdfDoc = rendered.ToPdfDocument(new PdfExportOptions
        {
            Fonts = fonts,
            FitToPagesWide = true
        });
        byte[] pdfBytes = pdfDoc.ToBytes();

        Assert.True(xlsxBytes.Length > 2_000);
        Assert.True(pdfDoc.Pages.Count >= 1);
        Assert.True(pdfBytes.Length > 2_000);
        Assert.StartsWith("%PDF-1.4", System.Text.Encoding.ASCII.GetString(pdfBytes, 0, 8), StringComparison.Ordinal);
    }

    [Fact]
    public void WideDynamicReport_2000RowsBy80Cols_StreamingFlushMatchesExactDimensionAndTotals()
    {
        string templatePath = Path.Combine(GoldenDir, "02_report_multipage.xlsx");
        const int dataRows = 2_000;
        const int dynamicCols = 70;
        const int startCol = 11;

        var items = new object[dataRows];
        DateTime baseDate = new(2026, 12, 1);
        for (int i = 0; i < dataRows; i++)
        {
            items[i] = new
            {
                EmployeeId = $"E{i + 1:D5}",
                FullName = $"Employee {i + 1}",
                Department = $"Dept-{(i % 5) + 1:D2}",
                WorkDate = baseDate.AddDays(i % 28),
                Note = "Standard",
                Amount = 100_000m + (i * 10m)
            };
        }

        TemplateOptions opts = new() { CompressionLevel = CompressionLevel.Fastest };
        RenderedWorkbook wb = SheetTemplate.Render(templatePath, new { PrintDate = baseDate, PrintBy = "Bench", Items = items }, opts);

        CellStyle headerStyle = new CellStyle
        {
            BackgroundColor = new PdfColor(226, 239, 218),
            Bold = true
        }.WithAllBorders();
        CellStyle decimalStyle = new() { NumberFormat = "#,##0.00000" };
        CellStyle intStyle = new() { NumberFormat = "#,##0" };

        // Write column-major just like enterprise multi-category reports
        decimal expectedLastColTotal = 0m;
        int firstDataRow = 6;
        int totalRow = firstDataRow + dataRows;

        for (int c = 0; c < dynamicCols; c++)
        {
            int col = startCol + c;
            bool isDecimal = c < 30;
            CellStyle valStyle = isDecimal ? decimalStyle : intStyle;

            wb.SetCell(5, col, $"Metric {c + 1:D2}", headerStyle);
            decimal colSum = 0m;
            for (int r = 0; r < dataRows; r++)
            {
                decimal val = isDecimal ? ((r + c) % 10) * 0.125m : (r + 1) * 100m + c;
                colSum += val;
                wb.SetCell(firstDataRow + r, col, val, valStyle);
            }

            wb.SetCell(totalRow, col, colSum, valStyle);
            if (c == dynamicCols - 1)
            {
                expectedLastColTotal = colSum;
            }
        }

        wb.AutoFitColumns();
        byte[] xlsxBytes = wb.ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(xlsxBytes);
        WorkbookStructure structure = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(structure.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);

        // Verify <dimension> expanded to cover last column (11 + 69 = 80 = CB) and totalRow
        string dimRef = doc.Root!.Element(ns + "dimension")!.Attribute("ref")!.Value;
        Assert.True(CellRange.TryParse(dimRef, out CellRange dimRange));
        Assert.True(dimRange.End.Column >= startCol + dynamicCols - 1);
        Assert.True(dimRange.End.Row >= totalRow);

        string lastColAddr = new CellAddress(totalRow, startCol + dynamicCols - 1).ToRelativeString();
        string actualTotalText = GetCellRawValue(doc, ns, lastColAddr)!;
        Assert.Equal(expectedLastColTotal, decimal.Parse(actualTotalText, CultureInfo.InvariantCulture));
    }

    [Fact]
    public void AutoFitColumns_InheritsExistingTemplateCellStyle_WhenSetCellOverridesWithoutStyle()
    {
        // Build a template where cell B2 already has custom number format #,##0.00000 and bold 14pt font
        string templatePath = Path.Combine(GoldenDir, "02_report_multipage.xlsx");
        byte[] styledTemplate = SheetTemplate.Render(templatePath, new { Items = Array.Empty<object>() })
            .SetCell(2, 12, 1m, new CellStyle { NumberFormat = "#,##0.00000", Bold = true, FontSize = 14.0 })
            .ToExcelBytes();

        // Override L2 with 0m WITHOUT passing a style -> AutoFitColumns must inherit L2's template style (#,##0.00000 + bold 14pt)
        byte[] outBytes = SheetTemplate.Render(styledTemplate, new { Items = Array.Empty<object>() })
            .SetCell(2, 12, 0m)
            .AutoFitColumns(minWidth: 5.0, maxWidth: 160.0)
            .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(outBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);
        Dictionary<int, double> widths = ReadColumnWidths(doc.Root!, ns);

        // "0.00000" (7 chars) * 1.05 * (14/11) * 1.08 + 3.2 ~= 13.3 -> must be well above plain "0" (~4.25)
        Assert.True(widths[12] >= 12.0, $"Expected inherited #,##0.00000 14pt bold width >= 12.0, got {widths[12]}");
    }

    [Fact]
    public void AutoFitRows_InheritsTemplateWrapText_WhenSetCellOverridesWithoutStyle()
    {
        string templatePath = Path.Combine(GoldenDir, "02_report_multipage.xlsx");
        byte[] wrappedTemplate = SheetTemplate.Render(templatePath, new { Items = Array.Empty<object>() })
            .SetCell(2, 12, "Init", new CellStyle { WrapText = true })
            .SetColumnWidth(12, 12.0)
            .ToExcelBytes();

        // Override L2 with long text WITHOUT passing WrapText -> AutoFitRows must inherit template wrapText="1"
        byte[] outBytes = SheetTemplate.Render(wrappedTemplate, new { Items = Array.Empty<object>() })
            .SetCell(2, 12, "This long description must wrap across multiple lines inside narrow column L")
            .AutoFitRows()
            .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(outBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);

        double row2Height = GetRowHeight(doc, ns, 2);
        Assert.True(row2Height >= 60.0, $"Expected inherited WrapText row height >= 60pt, got {row2Height}");
    }

    [Fact]
    public void TableRowRepeater_DerivedDateStyle_SyncsIntoStyleSheetInfoForAutoFit()
    {
        // Create a template whose repeating cell {{Items.When}} has General style (numFmtId=0)
        byte[] templateBytes = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:A2"/>
                  <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>D</t></is></c></row>
                    <row r="2"><c r="A2" t="inlineStr"><is><t>{{Items.When}}</t></is></c></row>
                  </sheetData>
                </worksheet>
                """);

        byte[] outBytes = SheetTemplate.Render(templateBytes, new
        {
            Items = new[] { new { When = new DateTime(2026, 12, 29) } }
        })
        .AutoFitColumns(minWidth: 4.0, maxWidth: 160.0)
        .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(outBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);
        Dictionary<int, double> widths = ReadColumnWidths(doc.Root!, ns);

        // Derived date style (numFmtId=14) must be recognized by AutoFit (~14.2 chars, not raw "46385" ~8.5)
        Assert.True(widths[1] >= 13.0, $"Expected date auto-fit width >= 13.0, got {widths[1]}");
        Assert.True(wb.Styles.IsDateStyle(GetCellStyleIndex(doc, ns, "A2")));
    }

    [Fact]
    public void CellStyle_BorderColorAlone_RecolorsExistingTemplateBorders_AndInvalidFontSizeThrows()
    {
        string templatePath = Path.Combine(GoldenDir, "02_report_multipage.xlsx");
        byte[] borderedTemplate = SheetTemplate.Render(templatePath, new { Items = Array.Empty<object>() })
            .SetCell(2, 12, "Box", CellStyle.AllBorders(CellBorderStyle.Thin))
            .ToExcelBytes();

        // Recolor existing borders using ONLY BorderColor
        byte[] recoloredBytes = SheetTemplate.Render(borderedTemplate, new { Items = Array.Empty<object>() })
            .SetCellStyle(2, 12, new CellStyle { BorderColor = new PdfColor(255, 0, 0) })
            .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(recoloredBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);
        ExcelStyleSheet styles = ExcelStyleSheet.Load(pkg);

        ExcelCellStyle cellStyle = styles.GetStyle(GetCellStyleIndex(doc, ns, "L2"));
        Assert.Equal(ExcelBorderStyle.Thin, cellStyle.Border.Top.Style);
        Assert.Equal(new PdfColor(255, 0, 0), cellStyle.Border.Top.Color);
        Assert.Equal(new PdfColor(255, 0, 0), cellStyle.Border.Bottom.Color);

        // Invalid FontSize and empty FontName must throw rather than corrupting styles.xml
        RenderedWorkbook invalidWb = SheetTemplate.Render(templatePath, new { Items = Array.Empty<object>() });
        Assert.Throws<ArgumentOutOfRangeException>(() => invalidWb.SetCell(2, 12, "X", new CellStyle { FontSize = 0 }));
        Assert.Throws<ArgumentOutOfRangeException>(() => invalidWb.SetCell(2, 12, "X", new CellStyle { FontSize = -5 }));
        Assert.Throws<ArgumentOutOfRangeException>(() => invalidWb.SetCell(2, 12, "X", new CellStyle { FontSize = double.NaN }));
        Assert.Throws<ArgumentException>(() => invalidWb.SetCell(2, 12, "X", new CellStyle { FontName = "   " }));
    }

    [Fact]
    public void StreamingSerializer_MinimalTemplateWithoutDimensionAndUnsortedXml_EmitsValidDimensionAndSortedCells()
    {
        // Deliberately omit <dimension> and place rows/cells out of ascending order
        byte[] minimalTemplate = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetPr/>
                  <sheetData>
                    <row r="5"><c r="D5"><v>40</v></c><c r="A5"><v>10</v></c></row>
                    <row r="2"><c r="C2"><v>30</v></c><c r="B2"><v>20</v></c></row>
                  </sheetData>
                </worksheet>
                """);

        byte[] outBytes = SheetTemplate.Render(minimalTemplate, new { })
            .SetCell(2, 1, "First")
            .SetCell(5, 2, 25)
            .SetCell(8, 6, 99)
            .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(outBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);

        // <dimension> must be emitted in strict CT_Worksheet order (after sheetPr, before sheetData)
        List<string> children = doc.Root!.Elements().Select(e => e.Name.LocalName).ToList();
        Assert.Equal("sheetPr", children[0]);
        Assert.Equal("dimension", children[1]);
        Assert.Equal("A2:F8", doc.Root!.Element(ns + "dimension")!.Attribute("ref")!.Value);

        // Rows and cells must be strictly ascending
        List<int> rowNums = doc.Root!.Element(ns + "sheetData")!
            .Elements(ns + "row")
            .Select(r => int.Parse(r.Attribute("r")!.Value, CultureInfo.InvariantCulture))
            .ToList();
        Assert.Equal([2, 5, 8], rowNums);

        XElement row2 = doc.Root!.Element(ns + "sheetData")!.Elements(ns + "row").First();
        List<string> row2Cells = row2.Elements(ns + "c").Select(c => c.Attribute("r")!.Value).ToList();
        Assert.Equal(["A2", "B2", "C2"], row2Cells);

        XElement row5 = doc.Root!.Element(ns + "sheetData")!.Elements(ns + "row").Skip(1).First();
        List<string> row5Cells = row5.Elements(ns + "c").Select(c => c.Attribute("r")!.Value).ToList();
        Assert.Equal(["A5", "B5", "D5"], row5Cells);
    }

    [Fact]
    public void SharedStringTable_SanitizesInvalidXmlControlCharacters_FromTemplateBindingAndSetCell()
    {
        byte[] templateBytes = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:A2"/>
                  <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>{{Header}}</t></is></c></row>
                    <row r="2"><c r="A2" t="inlineStr"><is><t>{{Items.Name}}</t></is></c></row>
                  </sheetData>
                </worksheet>
                """);

        string dirtyHeader = "Report\0Title\u000B\u001F\nLine2";
        string dirtyRow = "Item\u0001Alpha\u000C\tTab";
        string dirtyPatch = "Patched\u0002Value";

        byte[] outBytes = SheetTemplate.Render(templateBytes, new
        {
            Header = dirtyHeader,
            Items = new[] { new { Name = dirtyRow } }
        })
        .SetCell("B1", dirtyPatch)
        .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(outBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);

        Assert.Equal("ReportTitle\nLine2", GetCellStringValue(doc, ns, "A1", wb.SharedStrings));
        Assert.Equal("ItemAlpha\tTab", GetCellStringValue(doc, ns, "A2", wb.SharedStrings));
        Assert.Equal("PatchedValue", GetCellStringValue(doc, ns, "B1", wb.SharedStrings));
    }

    [Fact]
    public void AutoFitRows_ReadsWideColumnSpansBeyondColumn512()
    {
        // Wide template <col min="1" max="16384" width="60"/> with wrapped text placed at column 600
        byte[] templateBytes = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:A1"/>
                  <cols><col min="1" max="16384" width="60" customWidth="1"/></cols>
                  <sheetData>
                    <row r="1"><c r="A1"><v>1</v></c></row>
                  </sheetData>
                </worksheet>
                """);

        // 40-char string fits on 1 line inside width=60 (height ~18.5pt), whereas width=8.43 fallback would wrap to 7+ lines (>100pt!)
        byte[] outBytes = SheetTemplate.Render(templateBytes, new { })
            .SetCell(2, 600, "Forty character line that fits in 60ch!!", new CellStyle { WrapText = true })
            .AutoFitRows(shrinkToFit: true)
            .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(outBytes);
        WorkbookStructure wb = WorkbookStructure.Load(pkg);
        XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);

        double row2Height = GetRowHeight(doc, ns, 2);
        Assert.True(row2Height <= 25.0, $"Expected 1-line height <= 25pt for width=60 at col 600, got {row2Height}");
    }

    [Fact]
    public void ReplaceText_SkipsOverwrittenXmlCell_AndRepeatedFlushAfterMutationWorks()
    {
        byte[] templateBytes = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:B1"/>
                  <sheetData>
                    <row r="1">
                      <c r="A1" t="inlineStr"><is><t>Token XXX</t></is></c>
                      <c r="B1" t="inlineStr"><is><t>Keep XXX</t></is></c>
                    </row>
                  </sheetData>
                </worksheet>
                """);

        RenderedWorkbook wb = SheetTemplate.Render(templateBytes, new { });
        wb.SetCell("A1", "Overwritten Clean");
        wb.ReplaceText("XXX", "REPLACED");

        byte[] firstBytes = wb.ToExcelBytes();
        wb.SetCell("C1", "Added After First Flush");
        byte[] secondBytes = wb.ToExcelBytes();

        XlsxPackage pkg1 = XlsxPackage.Load(firstBytes);
        WorkbookStructure wb1 = WorkbookStructure.Load(pkg1);
        XDocument doc1 = pkg1.LoadPartXml(wb1.GetWorksheet().PartPath)!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc1.Root!);
        Assert.Equal("Overwritten Clean", GetCellStringValue(doc1, ns, "A1", wb1.SharedStrings));
        Assert.Equal("Keep REPLACED", GetCellStringValue(doc1, ns, "B1", wb1.SharedStrings));
        Assert.Null(FindCell(doc1, ns, "C1"));

        XlsxPackage pkg2 = XlsxPackage.Load(secondBytes);
        WorkbookStructure wb2 = WorkbookStructure.Load(pkg2);
        XDocument doc2 = pkg2.LoadPartXml(wb2.GetWorksheet().PartPath)!;
        Assert.Equal("Added After First Flush", GetCellStringValue(doc2, ns, "C1", wb2.SharedStrings));
    }

    [Fact]
    public void DataBinder_CompiledExpressionGetters_WorkOnStructsShadowedPropertiesAnd32Threads()
    {
        byte[] templateBytes = BuildMinimalWorkbook(
            sheetXml: """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:C2"/>
                  <sheetData>
                    <row r="1">
                      <c r="A1" t="inlineStr"><is><t>{{Meta.Label}}</t></is></c>
                      <c r="B1" t="inlineStr"><is><t>{{Shadow.Value}}</t></is></c>
                      <c r="C1" t="inlineStr"><is><t>{{Tag.Code}}</t></is></c>
                    </row>
                    <row r="2">
                      <c r="A2" t="inlineStr"><is><t>{{Items.Id}}</t></is></c>
                      <c r="B2" t="inlineStr"><is><t>{{Items.Score}}</t></is></c>
                      <c r="C2" t="inlineStr"><is><t>{{Items.Label}}</t></is></c>
                    </row>
                  </sheetData>
                </worksheet>
                """);

        CompiledSheetTemplate blueprint = SheetTemplate.Compile(templateBytes);
        Parallel.For(0, 32, new ParallelOptions { MaxDegreeOfParallelism = 32 }, worker =>
        {
            var model = new
            {
                Meta = new StructMeta($"Worker-{worker}", worker),
                Shadow = new DerivedShadowed { Value = $"Derived-{worker}" },
                Tag = new RecordStructTag($"T{worker:D2}"),
                Items = new StructItem[]
                {
                    new(worker + 1, 99.5m, "Alpha"),
                    new(worker + 2, 88.25m, "Beta")
                }
            };

            byte[] xlsxBytes = blueprint.Render(model).ToExcelBytes();
            XlsxPackage pkg = XlsxPackage.Load(xlsxBytes);
            WorkbookStructure wb = WorkbookStructure.Load(pkg);
            XDocument doc = pkg.LoadPartXml(wb.GetWorksheet().PartPath)!;
            XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);

            Assert.Equal($"Worker-{worker}", GetCellStringValue(doc, ns, "A1", wb.SharedStrings));
            Assert.Equal($"Derived-{worker}", GetCellStringValue(doc, ns, "B1", wb.SharedStrings));
            Assert.Equal($"T{worker:D2}", GetCellStringValue(doc, ns, "C1", wb.SharedStrings));
            Assert.Equal((worker + 1).ToString(CultureInfo.InvariantCulture), GetCellRawValue(doc, ns, "A2"));
            Assert.Equal("88.25", GetCellRawValue(doc, ns, "B3"));
        });
    }

    private static byte[] BuildMinimalWorkbook(string sheetXml)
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
            WriteZipEntry(zip, "xl/worksheets/sheet1.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + sheetXml);
        }

        return ms.ToArray();
    }

    private static void WriteZipEntry(ZipArchive zip, string path, string content)
    {
        ZipArchiveEntry entry = zip.CreateEntry(path, CompressionLevel.Fastest);
        using StreamWriter writer = new(entry.Open(), new System.Text.UTF8Encoding(false));
        writer.Write(content);
    }

    private readonly struct StructMeta(string label, int index)
    {
        public string Label { get; } = label;
        public int Index { get; } = index;
    }

    private readonly record struct RecordStructTag(string Code);

    private readonly record struct StructItem(int Id, decimal Score, string Label);

    private class BaseShadowed
    {
        public object Value { get; set; } = "Base";
    }

    private sealed class DerivedShadowed : BaseShadowed
    {
        public new string Value { get; set; } = "Derived";
    }

    [Fact]
    public void AutoFitColumns_UnwrappedMultilineAndRomanNumerals_MeasuresFullSingleLineWidth()
    {
        byte[] template = CreateMinimalWorkbookWithCustomSheet(
            """<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>""");
        const string multiLineText = "A01 - Alpha,\nA02 - Beta,\nAZZ - Gamma,\nV01 - Delta";

        byte[] outBytes = SheetTemplate.Render(template, new { })
            .SetCell(1, 1, multiLineText, new CellStyle { WrapText = false })
            .SetCell(1, 2, multiLineText, new CellStyle { WrapText = true })
            .SetCell(1, 3, "B130 - Specialist Level Ⅲ")
            .AutoFitColumns(minWidth: 8, maxWidth: 255)
            .ToExcelBytes();

        XlsxPackage pkg = XlsxPackage.Load(outBytes);
        XDocument doc = pkg.LoadPartXml("xl/worksheets/sheet1.xml")!;
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(doc.Root!);
        Dictionary<int, double> widths = ReadColumnWidths(doc.Root!, ns);

        // Unwrapped cell renders on 1 continuous horizontal line in Excel -> much wider than wrapped cell
        Assert.True(widths[1] > 45.0, $"Expected unwrapped multiline col width > 45, got {widths[1]}");
        Assert.True(widths[1] > widths[2] * 2.0, $"Expected unwrapped width ({widths[1]}) > 2x wrapped width ({widths[2]}).");
        Assert.True(widths[3] >= 25.0, $"Expected Roman numeral width >= 25, got {widths[3]}");
    }

    [Fact]
    public void AutoFitColumns_ManyMergedCells_CompletesInLinearTime()
    {
        StringBuilder rowsXml = new();
        StringBuilder mergesXml = new();
        const int rowCount = 2_000;
        for (int r = 1; r <= rowCount; r++)
        {
            rowsXml.Append(CultureInfo.InvariantCulture, $"<row r=\"{r}\"><c r=\"A{r}\" t=\"inlineStr\"><is><t>Merged Title {r}</t></is></c><c r=\"C{r}\" t=\"inlineStr\"><is><t>Detail Value {r}</t></is></c></row>");
            mergesXml.Append(CultureInfo.InvariantCulture, $"<mergeCell ref=\"A{r}:B{r}\"/><mergeCell ref=\"D{r}:E{r}\"/>");
        }

        string sheetXml = $"""
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <dimension ref="A1:E{rowCount}"/>
              <sheetData>{rowsXml}</sheetData>
              <mergeCells count="{rowCount * 2}">{mergesXml}</mergeCells>
            </worksheet>
            """;

        byte[] template = CreateMinimalWorkbookWithCustomSheet(sheetXml);
        Stopwatch sw = Stopwatch.StartNew();
        byte[] outBytes = SheetTemplate.Render(template, new { })
            .AutoFitColumns(minWidth: 8, maxWidth: 80)
            .AutoFitRows()
            .ToExcelBytes();
        sw.Stop();

        Assert.True(outBytes.Length > 0);
        Assert.True(sw.ElapsedMilliseconds < 5_000, $"AutoFit with 4,000 merges took too long: {sw.ElapsedMilliseconds} ms.");
    }

    private static byte[] CreateMinimalWorkbookWithCustomSheet(string sheetXml)
    {
        using MemoryStream ms = new();
        using (ZipArchive zip = new(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteTextEntry(zip, "[Content_Types].xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                </Types>
                """);
            WriteTextEntry(zip, "_rels/.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);
            WriteTextEntry(zip, "xl/workbook.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
                </workbook>
                """);
            WriteTextEntry(zip, "xl/_rels/workbook.xml.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                </Relationships>
                """);
            WriteTextEntry(zip, "xl/worksheets/sheet1.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + sheetXml);
        }

        return ms.ToArray();
    }

    private static void WriteTextEntry(ZipArchive zip, string path, string content)
    {
        ZipArchiveEntry entry = zip.CreateEntry(path, CompressionLevel.Fastest);
        using StreamWriter writer = new(entry.Open(), new UTF8Encoding(false));
        writer.Write(content);
    }

    private static int GetCellStyleIndex(XDocument doc, XNamespace ns, string cellRef)
    {
        XElement? cell = FindCell(doc, ns, cellRef);
        Assert.NotNull(cell);
        string? sAttr = cell!.Attribute("s")?.Value;
        return int.TryParse(sAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int idx) ? idx : 0;
    }

    private static string? GetCellRawValue(XDocument doc, XNamespace ns, string cellRef) =>
        FindCell(doc, ns, cellRef)?.Element(ns + "v")?.Value;

    private static string GetCellStringValue(XDocument doc, XNamespace ns, string cellRef, SharedStringTable sst)
    {
        XElement? cell = FindCell(doc, ns, cellRef);
        Assert.NotNull(cell);
        Assert.Equal("s", cell!.Attribute("t")?.Value);
        int idx = int.Parse(cell.Element(ns + "v")!.Value, CultureInfo.InvariantCulture);
        return sst.GetTextOrEmpty(idx);
    }

    private static XElement? FindCell(XDocument doc, XNamespace ns, string cellRef) =>
        doc.Root!
            .Element(ns + "sheetData")!
            .Elements(ns + "row")
            .SelectMany(r => r.Elements(ns + "c"))
            .FirstOrDefault(c => string.Equals(c.Attribute("r")?.Value, cellRef, StringComparison.OrdinalIgnoreCase));

    private static Dictionary<int, double> ReadColumnWidths(XElement root, XNamespace ns)
    {
        Dictionary<int, double> map = [];
        XElement? cols = root.Element(ns + "cols");
        if (cols is null)
        {
            return map;
        }

        foreach (XElement col in cols.Elements(ns + "col"))
        {
            int min = int.Parse(col.Attribute("min")!.Value, CultureInfo.InvariantCulture);
            int max = int.Parse(col.Attribute("max")!.Value, CultureInfo.InvariantCulture);
            double w = double.Parse(col.Attribute("width")!.Value, CultureInfo.InvariantCulture);
            for (int c = min; c <= max; c++)
            {
                map[c] = w;
            }
        }

        return map;
    }

    private static double GetRowHeight(XDocument doc, XNamespace ns, int rowNum)
    {
        XElement? row = doc.Root!
            .Element(ns + "sheetData")!
            .Elements(ns + "row")
            .FirstOrDefault(r => string.Equals(r.Attribute("r")?.Value, rowNum.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal));
        Assert.NotNull(row);
        return double.Parse(row!.Attribute("ht")!.Value, CultureInfo.InvariantCulture);
    }
}
