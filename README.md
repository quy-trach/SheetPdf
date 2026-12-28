# SheetPdf

**Zero-dependency, pure C# (.NET 10) unified Excel (`.xlsx`) and PDF (`ISO 32000`) library — MIT Licensed.**

SheetPdf is a self-contained document engine built strictly on the .NET 10 Base Class Library (`ZipArchive`, `System.Xml.Linq`, `ZLibStream`, `BinaryPrimitives`, `Span<T>`). It requires no `SkiaSharp`, no `libgdiplus`, no native C/C++ binaries, and no headless browser or LibreOffice containers — running identically across Windows, Linux Alpine Docker, macOS, and serverless environments.

> **Version:** `v1.0.0` — Production-ready `.NET 10` release verified with 138 automated tests (including 5,000-row & 32-thread concurrency suites), 100,000-row benchmarks, and real-world ASP.NET Core migration. See [`CHANGELOG.md`](CHANGELOG.md) and [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md).

---

## Installation

```bash
dotnet add package SheetPdf
```

---

## Key Capabilities

- **Zero External Dependencies:** `SheetPdf.dll` references only `System.*` BCL assemblies (verified automatically by `ArchitectureTests` on every build).
- **Unified 2-in-1 Template Pipeline:** Design one `.xlsx` business template in Microsoft Excel, bind a single .NET model, and emit both **`.xlsx`** (live formulas intact, zero Repair warnings) and **`.pdf`** (matching A4 print preview with in-memory formula evaluation).
- **Standalone Excel-to-PDF Conversion:** Convert existing `.xlsx` files, streams, or byte arrays directly to print-ready PDF (`styles.xml`, `theme1.xml` + HSL tint, 64-color legacy palette, `numFmt`, merged cells, borders, wrapped row auto-expansion, `drawing1.xml` images, `FitToPagesWide`, repeating `Print_Titles`, native headers/footers).
- **Multilingual TrueType (`.ttf` / `.ttc`) PDF Engine:** Native Big-Endian TrueType parser with Unicode NFC normalization, `/Type0` + `/CIDFontType2` + `/ToUnicode` CMap (lossless Vietnamese, Traditional/Simplified Chinese, and European copy-paste), per-character font fallback, and recursive composite glyph subsetting.
- **Enterprise Excel Import & Code-First Export:**
  - `ExcelImporter.Read<T>`: Multi-row headers (`HeaderRow`, `DataStartRow`), template header validation, leading-zero preservation, dual Excel serial / text date parsing, and structured per-cell `ImportResult<T>.Errors`.
  - `ExcelExporter.Write<T>` & `WriteSheets`: One-line code-first `.xlsx` generation with CJK/Vietnamese column auto-fit, styled headers, freeze pane, and AutoFilter.
- **Thread-Safe & Zero Warmup:** Compile templates once into immutable `CompiledSheetTemplate` blueprints and share a thread-safe `FontRegistry` across concurrent HTTP requests without synchronization locks.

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

### 4. Enterprise Excel Import with Structured Validation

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

### 5. Linux / Alpine Docker Font Configuration

Minimal Linux containers typically ship without system TrueType fonts. Bundle Noto (or your corporate `.ttf`/`.ttc`) fonts with your application and register them once at startup:

```csharp
FontRegistry fonts = new FontRegistry()
    .AddDirectory(Path.Combine(AppContext.BaseDirectory, "fonts"))
    .SetFallbackOrder("Noto Sans", "Noto Sans TC");
```

On Windows, macOS, or full Linux desktops, `new FontRegistry().UseSystemFonts()` discovers standard installed TrueType faces automatically without failing if any file is absent.

---

## Performance Benchmarks

Measured in `Release` mode via `dotnet run --project benchmarks/SheetPdf.Benchmarks -c Release` on `.NET 10.0.1` (Windows x64, 20 logical cores, 22 TrueType faces loaded, real bilingual Vietnamese + Traditional Chinese + English data, live formulas, and TrueType glyph subsetting enabled).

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

---

## Scope Firewall

SheetPdf focuses strictly on the core 80% of enterprise business documents (invoices, statements, bilingual reports, data exports, structured uploads) to keep the binary lightweight (~212 KB `.nupkg`) and maintainable:

| Supported in `v1.0` | Deferred / Out of Scope |
|---|---|
| `.xlsx` templates (`{{Field\|fmt}}`, `&=SmartMarkers`, Rich Text, 1-row table repeat, formula/merge/drawing shifting) | Multi-row block repeat (`{{#Items}}...{{/Items}}`, planned `v1.1+`) |
| TrueType `.ttf` & `.ttc` Unicode, NFC, fallback chains, recursive glyph subsetting, JPEG & PNG (`/SMask`) | OpenType CFF (`.otf` / `OTTO`, planned `v1.2+`) |
| In-memory formula evaluator (`SUM`, `COUNT`, `COUNTA`, `AVERAGE`, `MIN`, `MAX`, `PRODUCT`, `SUBTOTAL`, `ROUND`/`UP`/`DOWN`, `ABS`, `INT`, `MOD`, `IF`, `IFERROR`, cross-sheet refs) | Full Excel formula engine (`VLOOKUP`, `XLOOKUP`, array formulas) |
| Full `styles.xml` + `theme1.xml` colors, borders, alignments, `numFmt`, `PageSetup`, `Print_Titles`, headers/footers | Charts, PivotTables, Conditional Formatting PDF rules, rotated cell text, VBA `.xlsm`, legacy binary `.xls` |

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

- [Changelog (`CHANGELOG.md`)](CHANGELOG.md)
- [Architecture & Internals (`docs/ARCHITECTURE.md`)](docs/ARCHITECTURE.md)
- [Technical Specification (`docs/SPEC.md`)](docs/SPEC.md)
- [Roadmap & Scope Firewall (`docs/ROADMAP.md`)](docs/ROADMAP.md)
- [Execution Plan & Progress (`docs/PLAN.md`)](docs/PLAN.md)

## License

Released under the [MIT License](LICENSE).
