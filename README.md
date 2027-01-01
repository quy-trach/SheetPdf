# SheetPdf

[![NuGet](https://img.shields.io/nuget/v/SheetPdf.svg)](https://www.nuget.org/packages/SheetPdf)
[![CI](https://github.com/quy-trach/SheetPdf/actions/workflows/ci.yml/badge.svg)](https://github.com/quy-trach/SheetPdf/actions/workflows/ci.yml)
[![License: MPL-2.0](https://img.shields.io/badge/License-MPL--2.0-blue.svg)](https://github.com/quy-trach/SheetPdf/blob/main/LICENSE)

**A pure C# (`.NET 8 LTS` & `.NET 10`) library for reading/writing Excel (`.xlsx`) and generating PDF (`ISO 32000`) with no external NuGet dependencies — licensed under `MPL-2.0`.**

SheetPdf is built directly on the .NET Base Class Library (`ZipArchive`, `System.Xml.Linq`, `XmlWriter`, `ZLibStream`, `BinaryPrimitives`, `Span<T>`). It does not depend on `SkiaSharp`, `libgdiplus`, native binaries, headless browsers, or LibreOffice, so it runs consistently on Windows, Linux (including Alpine containers), and macOS.

> **Version:** `v1.1.1` — Multi-targeted for `.NET 8 LTS` and `.NET 10`, covered by 173 automated tests per target framework (346 total test runs). Includes dynamic cell styling, column/row AutoFit, streaming flush for large patched sheets, wrapped/clipped PDF text boxes, horizontal page breaks, multi-row repeating template blocks, and per-section PDF page fitting (`FitPageBreakSectionsToOnePage`). See [`CHANGELOG.md`](https://github.com/quy-trach/SheetPdf/blob/main/CHANGELOG.md) and [`docs/ARCHITECTURE.md`](https://github.com/quy-trach/SheetPdf/blob/main/docs/ARCHITECTURE.md).

### Sample Output (`.xlsx` -> `.pdf`)

Generated directly by `SheetPdf v1.1.1` in pure C# with no external NuGet dependencies (dynamic `CellStyle` borders/fills, `$#,##0.00` number formatting, `AutoFitRows`, `FitToPagesWide`, and TrueType Unicode + font fallback across English, German, Vietnamese, Japanese, Traditional Chinese, Swedish, French, Polish, and Portuguese — **6.1 KB `.xlsx` / 76.4 KB `.pdf`** with embedded subsetted fonts):

![Sample international multilingual PDF output rendered by SheetPdf v1.1.1](https://raw.githubusercontent.com/quy-trach/SheetPdf/main/docs/assets/sample-report-pdf.png)

---

## Installation

```bash
dotnet add package SheetPdf
```

---

## Key Capabilities

- **No External NuGet Dependencies (`.NET 8` & `.NET 10`):** Multi-targeted `net8.0;net10.0` package referencing only `System.*` BCL assemblies (checked by `ArchitectureTests` on each build).
- **Single Template -> `.xlsx` & `.pdf`:** Start from an `.xlsx` template created in Excel, bind a .NET object or dictionary, and output `.xlsx` (with live formulas preserved) and/or `.pdf` (using the sheet layout and a built-in formula subset).
- **Multi-Row Repeating Blocks & Page Breaks:** Repeat multi-row sections using `{{#Records}}` or `{{#Records:pagebreak}}` ... `{{/Records}}` (supporting nested single-row tables, merges, formulas, `Print_Area`, hyperlinks, and drawing anchors), or insert explicit `<rowBreaks>` via `AddHorizontalPageBreak(afterRow)`.
- **Dynamic Styling, AutoFit & Streaming Flush:** Apply dynamic `SetCell`, `SetCellStyle`, `SetRangeStyle` (`CellStyle`), `AutoFitColumns`, and `AutoFitRows` buffered in memory and flushed through `XmlWriter` without building DOM nodes for patched cells.
- **Direct `.xlsx` -> `.pdf` Conversion:** Render existing `.xlsx` files, streams, or byte arrays to PDF (`styles.xml`, `theme1.xml` + HSL tint, legacy indexed palette, `numFmt`, merged cells, borders, wrapped rows, `drawing1.xml` images, manual `<rowBreaks>`, `FitToPagesWide`, repeating `Print_Titles`, headers/footers).
- **TrueType (`.ttf` / `.ttc`) Unicode PDF Support:** Built-in Big-Endian TrueType parser with Unicode NFC normalization, `/Type0` + `/CIDFontType2` + `/ToUnicode` CMap (for Vietnamese, Traditional/Simplified Chinese, and Latin text copy-paste), fallback font chains, composite glyph subsetting, and `PdfPageCanvas.DrawTextInBox` / `MeasureTextBoxHeight`.
- **Excel Import & Code-First Export:**
  - `ExcelImporter.Read<T>`: Configurable `HeaderRow` / `DataStartRow`, template header validation, leading-zero preservation, Excel serial & text date parsing, and per-cell `ImportResult<T>.Errors`.
  - `ExcelExporter.Write<T>` & `WriteSheets`: Code-first `.xlsx` generation with CJK/Vietnamese column auto-fit, styled headers, freeze pane, and AutoFilter.
- **Thread-Safe Templates & Fonts:** Compiled templates (`CompiledSheetTemplate`) are immutable and `FontRegistry` is safe to share across concurrent requests.

---

## Quick Start

### 1. Unified Template Binding -> `.xlsx` & `.pdf`

```csharp
using SheetPdf;

// Compile once at startup or cache as a singleton (immutable & thread-safe)
CompiledSheetTemplate template = SheetTemplate.Compile("templates/invoice.xlsx");

// Reuse one thread-safe FontRegistry across requests
FontRegistry fonts = new FontRegistry()
    .AddFont("fonts/NotoSans-Regular.ttf")
    .AddFont("fonts/NotoSans-Bold.ttf")
    .AddFont("fonts/NotoSansTC-Regular.ttf")
    .SetFallbackOrder("Noto Sans", "Noto Sans TC");

// Render per request with fluent hybrid overrides
RenderedWorkbook rendered = template.Render(invoiceData)
    .SetCell("B2", "HQ-01")
    .ReplaceText("YYYY/MM", "2026/12");

rendered.ToExcel("out/invoice.xlsx");
rendered.ToPdf("out/invoice.pdf", new PdfExportOptions
{
    Fonts = fonts,
    SheetIndex = 0,
    PaperSize = PaperSize.A4,
    FitToPagesWide = true
});
```

### 2. Standalone `.xlsx` -> `.pdf` Conversion

```csharp
using SheetPdf;

ExcelToPdfConverter.Convert("report.xlsx", "report.pdf", new PdfExportOptions
{
    Fonts = fonts,
    FitToPagesWide = true,
    EvaluateFormulas = true
});
```

### 3. Template-Free Code-First Excel Export

```csharp
using SheetPdf;

ExcelExporter.Write(orders, "orders.xlsx", new ExcelExportOptions
{
    SheetName = "Orders",
    FreezeHeaderRow = true,
    EnableAutoFilter = true
});
```

### 4. Structured Excel Import with Validation

```csharp
using SheetPdf;

ImportResult<EmployeeRow> result = ExcelImporter.Read<EmployeeRow>(
    "upload.xlsx",
    new ExcelImportOptions
    {
        HeaderRow = 2,
        DataStartRow = 4
    }.ValidateHeadersAgainst("templates/upload_template.xlsx"));

if (!result.IsValid)
{
    foreach (ImportCellError err in result.Errors)
    {
        Console.WriteLine($"Row {err.RowNumber} ({err.CellAddress}): {err.Message}");
    }
}
```

### 5. Dynamic Cell Styling, AutoFit & Horizontal Page Breaks (`v1.1.0`)

```csharp
using SheetPdf;

CellStyle headerStyle = new CellStyle
{
    Bold = true,
    BackgroundColor = PdfColor.FromRgb(226, 239, 218),
    VerticalAlignment = CellVerticalAlignment.Center
}.WithAllBorders(CellBorderStyle.Thin);

CellStyle amountStyle = new CellStyle { NumberFormat = "#,##0" };

RenderedWorkbook report = SheetTemplate.Render("templates/summary.xlsx", model)
    .SetCell(4, 12, "Overtime Hours", headerStyle)
    .SetCell(5, 12, 125_000m, amountStyle)
    .SetRangeStyle("L4:Z4", headerStyle)
    .AddHorizontalPageBreak(afterRow: 40)
    .AutoFitColumns(minWidth: 10, maxWidth: 60)
    .AutoFitRows();

report.ToExcel("out/summary.xlsx");
```

### 6. Wrapped & Clipped PDF Text Boxes (`DrawTextInBox`, `v1.1.0`)

```csharp
using SheetPdf;

FontRegistry fonts = new FontRegistry().UseSystemFonts();
PdfDocument doc = PdfDocument.Create(pdf =>
{
    PdfPageCanvas page = pdf.AddPage(PaperSize.A4, PageOrientation.Portrait);
    double requiredHeight = PdfPageCanvas.MeasureTextBoxHeight(longText, maxWidth: 180, fontSize: 10, fonts: fonts);

    page.DrawRectangle(40, 40, 180, requiredHeight + 8, fillColor: null, strokeColor: PdfColor.Black);
    page.DrawTextInBox(
        longText,
        x: 44, y: 44, width: 172, height: requiredHeight,
        fontSize: 10, fonts: fonts,
        horizontalAlignment: PdfTextAlignment.Left,
        verticalAlignment: PdfVerticalAlignment.Middle,
        clip: true);
});
doc.Save("out/boxed.pdf");
```

### 7. Multi-Row Repeating Form Blocks (`{{#Collection:pagebreak}}`, `v1.1+`)

Wrap any multi-row form layout in an `.xlsx` template between `{{#Records:pagebreak}}` and `{{/Records}}` (nested single-row tables such as `{{Details.Amount}}` and `=SUM(...)` totals inside each block are supported automatically):

```csharp
RenderedWorkbook forms = SheetTemplate.Render("templates/approval_form.xlsx", new { Records = employees });
forms.ToExcel("out/approval_forms.xlsx"); // Each employee form gets its own page break
forms.ToPdf("out/approval_forms.pdf", new PdfExportOptions
{
    Fonts = fonts,
    FitToPagesWide = true,
    FitPageBreakSectionsToOnePage = true // Keeps each page-break block strictly on 1 PDF page
});
```

### 8. Linux / Alpine Docker Font Configuration

Minimal Linux containers typically ship without system TrueType fonts. Bundle Noto (or your corporate `.ttf`/`.ttc`) fonts with your application and register them once at startup:

```csharp
FontRegistry fonts = new FontRegistry()
    .AddDirectory(Path.Combine(AppContext.BaseDirectory, "fonts"))
    .SetFallbackOrder("Noto Sans", "Noto Sans TC");
```

On Windows, macOS, or full Linux desktops, `new FontRegistry().UseSystemFonts()` discovers standard installed TrueType faces automatically without failing if any file is absent.

---

## Performance Benchmarks

Measured locally in `Release` mode via `dotnet run --project benchmarks/SheetPdf.Benchmarks -c Release` on `.NET 10.0.1` (single Windows x64 developer machine, 20 logical cores, 22 TrueType faces loaded, synthetic bilingual Vietnamese + Traditional Chinese + English data, live formulas, and TrueType glyph subsetting enabled).

> **Note:** These figures are synthetic single-machine reference measurements intended to track regressions, not universal performance guarantees. Real-world latency varies with template complexity, hardware, runtime environment, and database/network overhead—always benchmark on your own workload and target environment.

### Invoice 2-in-1 Pipeline (`01_invoice_vat.xlsx`, PNG Logo + Unicode + Live Formulas)

| Scenario | Workload | Avg Latency | Throughput | Output Size | Allocated / Op |
|---|---|---:|---:|---:|---:|
| Single-Thread `.Render().ToExcelBytes()` | 100 ops | 1.49 ms | 672 docs/s | 14.4 KB | 605.4 KB |
| Single-Thread `.Render().ToPdfBytes()` | 100 ops | 9.05 ms | 111 docs/s | 124.3 KB | 4.43 MB |
| 32-Thread Parallel (`.ToExcel` + `.ToPdf`) | 128 ops / 32 threads | 2.40 ms/op | 417 docs/s | 138.7 KB | 4.58 MB |

### Large-Scale Excel Export & Import (`ExcelExporter` + `ExcelImporter`, 7 Columns)

| Rows | Export Time | `.xlsx` Size | Import Time | Round-Trip Validation |
|---:|---:|---:|---:|---|
| 1,000 | 15 ms | 38.7 KB | 16 ms | 100% exact |
| 10,000 | 207 ms | 356.5 KB | 256 ms | 100% exact |
| 50,000 | 1,555 ms | 1.73 MB | 1,180 ms | 100% exact |
| 100,000 | 2,196 ms | 3.45 MB | 2,118 ms | 100% exact |

### Template Repeat & Unified PDF Scaling (`02_report_multipage.xlsx`, Repeating Header + Live `SUM`/`COUNT`)

| Rows | Template -> `.xlsx` Time | `.xlsx` Size | Template -> `.pdf` Time | PDF Pages | Pages/sec | `.pdf` Size |
|---:|---:|---:|---:|---:|---:|---:|
| 1,000 | 51 ms | 40.6 KB | 192 ms | 45 | 234.1 | 276.5 KB |
| 5,000 | — | — | 534 ms | 223 | 417.4 | 1.08 MB |
| 10,000 | 404 ms | 320.6 KB | 778 ms | 445 | 571.7 | 2.08 MB |
| 20,000 | — | — | 1,503 ms | 890 | 592.0 | 4.10 MB |
| 50,000 | 1,469 ms | 1.53 MB | — | — | — | — |
| 100,000 | 1,880 ms | 3.04 MB | — | — | — | — |

### Dynamic Wide-Table Streaming Benchmark (`v1.1.0`, `WorksheetPatchBuffer` + `WorksheetStreamingSerializer`)

| Workload | Total Cells | Total Time (Build + Styles + AutoFit + `.xlsx` Zip) | `.xlsx` Size | Allocated |
|---|---:|---:|---:|---:|
| 9,000 rows × 87 columns (dynamic headers, colors, borders, `#,##0` & `#,##0.00000` formats, `AutoFitColumns`) | 783,174 | **554 ms** | 5.62 MB | 350.77 MB |

---

## Scope & Limitations

SheetPdf aims to cover common business document workflows (invoices, payroll/approval forms, tabular reports, and structured Excel imports) while keeping the package small (~494 KB dual-target `.nupkg`) and easy to maintain. It does **not** try to replace full spreadsheet engines or full-featured PDF design suites:

| Supported in `v1.1` | Not Currently Supported / Planned Later |
|---|---|
| `.xlsx` templates (`{{Field\|fmt}}`, `&=SmartMarkers`, Rich Text, 1-row table repeat, multi-row block repeat `{{#Collection[:pagebreak]}}...{{/Collection}}`, dynamic `CellStyle`, `AutoFitColumns`/`AutoFitRows`, `<rowBreaks>`, formula/merge/drawing/hyperlink shifting) | OpenType CFF (`.otf` / `OTTO`, planned `v1.2+`) |
| TrueType `.ttf` & `.ttc` Unicode, NFC, fallback chains, recursive glyph subsetting, JPEG & PNG (`/SMask`), `DrawTextInBox` wrapped/clipped text boxes | Full Excel formula engine (`VLOOKUP`, `SUMIFS`, `XLOOKUP`, array formulas — additional common functions planned for `v1.2+`) |
| In-memory formula evaluator for direct PDF export (`SUM`, `COUNT`, `COUNTA`, `AVERAGE`, `MIN`, `MAX`, `PRODUCT`, `SUBTOTAL`, `ROUND`/`UP`/`DOWN`, `ABS`, `INT`, `MOD`, `IF`, `IFERROR`, cross-sheet refs) | Charts, PivotTables, Conditional Formatting PDF rules, rotated cell text, VBA `.xlsm`, legacy binary `.xls` |
| `styles.xml` + `theme1.xml` colors, borders, alignments, `numFmt`, `PageSetup`, manual `<rowBreaks>`, `Print_Titles`, headers/footers | Multi-threaded PDF page compression & streaming `TableRowRepeater` (planned `v1.2+`) |

> **Note on Excel formulas outside the 16 built-in functions:** When exporting to **`.xlsx`**, all Excel formulas remain intact and Microsoft Excel calculates them normally on open (`fullCalcOnLoad="1"`). When converting directly to **`.pdf`** without Excel, SheetPdf falls back to any existing cached `<v>` value saved in the file; for newly bound data that requires unsupported functions (e.g., `VLOOKUP` or `SUMIFS`), compute the value in C# and bind it via `{{Field}}`.

---

## Building & Testing Locally

```bash
# Restore, build, and run the full xUnit suite (including 5,000-row & 32-thread concurrency tests)
dotnet test SheetPdf.sln --configuration Release

# Run the full benchmark suite (up to 100,000 Excel rows / 20,000 PDF rows)
dotnet run --project benchmarks/SheetPdf.Benchmarks -c Release

# Quick benchmark smoke run (10,000 Excel rows / 5,000 PDF rows)
dotnet run --project benchmarks/SheetPdf.Benchmarks -c Release -- --quick
```

---

## Documentation

- [Changelog (`CHANGELOG.md`)](https://github.com/quy-trach/SheetPdf/blob/main/CHANGELOG.md)
- [Architecture & Internals (`docs/ARCHITECTURE.md`)](https://github.com/quy-trach/SheetPdf/blob/main/docs/ARCHITECTURE.md)
- [Technical Specification (`docs/SPEC.md`)](https://github.com/quy-trach/SheetPdf/blob/main/docs/SPEC.md)
- [Roadmap & Scope Firewall (`docs/ROADMAP.md`)](https://github.com/quy-trach/SheetPdf/blob/main/docs/ROADMAP.md)
- [Execution Plan & Progress (`docs/PLAN.md`)](https://github.com/quy-trach/SheetPdf/blob/main/docs/PLAN.md)

## License

Released under the [Mozilla Public License 2.0 (MPL-2.0)](https://github.com/quy-trach/SheetPdf/blob/main/LICENSE) starting from `v1.1.0` (`v1.0.0` was released under MIT). You can freely use SheetPdf in open-source or closed-source commercial applications; if you modify SheetPdf's own source files, those file-level modifications must be shared under MPL-2.0.
