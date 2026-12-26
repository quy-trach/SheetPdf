# SheetPdf

**Zero-dependency, pure C# (.NET 10) unified Excel (`.xlsx`) & PDF (`ISO 32000`) library — MIT Licensed forever.**

> **Status:** `v0.3.0-alpha` (Active Development — Phase 1 Excel Core, Phase 2 PDF + TrueType Unicode Core, and Phase 3 Unified Excel-to-PDF Bridge Complete; Phase 4 Benchmarks & `v1.0.0` Release Next). See [`docs/PLAN.md`](docs/PLAN.md) for current milestone progress.

---

## Why SheetPdf?

- **100% Pure C# — Zero External Dependencies:** Built solely on the .NET 10 BCL (`ZipArchive`, `System.Xml`, `ZLibStream`). No `SkiaSharp`, no `libgdiplus`, no native binaries, no LibreOffice containers. Runs identically on Windows, Linux Alpine Docker, macOS, and serverless functions.
- **2-in-1 Unified Engine:** Populate a single `.xlsx` business template and export both **`.xlsx`** and **`.pdf`** from the same data model.
- **Multilingual TrueType (`.ttf` / `.ttc`) PDF Engine:** Native Big-Endian font reader with Unicode NFC normalization, `/CIDFontType2`, `/ToUnicode CMap` (accurate Vietnamese, Traditional/Simplified Chinese, and European copy-paste), automatic font fallback, and glyph subsetting.
- **Enterprise-Ready Excel Import:** Built for real multi-row bilingual upload templates (`HeaderRow`, `DataStartRow`, template header validation, leading-zero string preservation, structured per-row/cell error diagnostics).
- **Zero Warmup & Low Memory:** Compile templates once into immutable, thread-safe blueprints for high-concurrency web APIs.
- **MIT Licensed Forever:** Free for personal and commercial use with zero watermarks or revenue limits.

---

## Target API Preview

```csharp
using SheetPdf;

// 1. Render Excel & PDF from one .xlsx template
var template = SheetTemplate.Compile("invoice.xlsx");

var rendered = template.Render(invoiceData)
    .SetCell("B2", "HQ-01")
    .ReplaceText("YYYY/MM", "2026/12");

rendered.ToExcel("invoice_out.xlsx");
rendered.ToPdf("invoice_out.pdf", new PdfExportOptions
{
    PaperSize = PaperSize.A4,
    FitToPagesWide = true
});

// 2. Standalone .xlsx -> .pdf conversion (zero temp files)
ExcelToPdfConverter.Convert("report.xlsx", "report.pdf", new PdfExportOptions
{
    FitToPagesWide = true
});

// 3. Template-free 1-line Excel Export (POCOs, records, or dictionaries)
ExcelExporter.Write(orders, "orders.xlsx");

// 4. Enterprise Excel Import
var imported = ExcelImporter.Read<LeaveRow>("upload.xlsx", new ExcelImportOptions
{
    HeaderRow = 2,
    DataStartRow = 4
});
```

---

## Documentation

- [Technical Specification (`docs/SPEC.md`)](docs/SPEC.md)
- [Roadmap & Scope Firewall (`docs/ROADMAP.md`)](docs/ROADMAP.md)
- [Execution Plan & Progress (`docs/PLAN.md`)](docs/PLAN.md)

## License

Released under the [MIT License](LICENSE).
