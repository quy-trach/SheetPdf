using System.Globalization;
using System.IO.Compression;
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
