# Changelog

All notable changes to **SheetPdf** are documented in this file.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

---

## [1.0.0] - 2026-12-28

First stable release of **SheetPdf** — a 100% pure C# (`.NET 10`), zero-dependency unified Excel (`.xlsx`) and PDF (`ISO 32000`) engine licensed under MIT.

### Added

- **Pure C# OpenXML Excel Engine (`SheetTemplate`, `ExcelImporter`, `ExcelExporter`)**
  - Immutable, thread-safe `SheetTemplate.Compile(...)` blueprints with `ZipArchive` round-trip preservation, Zip-Bomb byte guards, and XML XXE protection.
  - Scalar binding (`{{Field}}`, `{{Field|formatter:arg}}`), optional Aspose Smart Marker compatibility (`&=result.Field`), cross-run Rich Text reconstruction, native Number/OADate/Boolean typing, fluent `.SetCell(...)` and `.ReplaceText(...)` overrides.
  - Repeating table row expansion with automatic row/cell/merge/`Print_Area`/`drawing*.xml` anchor shifting, formula range expansion (`=SUM(...)`, `=COUNT(...)`), `calcChain.xml` cleanup, and `fullCalcOnLoad="1"`.
  - Built-in formatters (`date`, `number`, `currency`, `vi_words`, `en_words`) and custom `ITemplateFormatter` extension hook.
  - Enterprise `ExcelImporter.Read<T>` with configurable `HeaderRow`/`DataStartRow`, template header validation (`ValidateHeadersAgainst`), leading-zero string preservation, dual serial/text date parsing, and structured per-cell `ImportResult<T>.Errors`.
  - Template-free `ExcelExporter.Write<T>` and multi-sheet `WriteSheets` with CJK/Vietnamese column auto-fit, styled headers, freeze pane, and AutoFilter.

- **Pure C# ISO 32000 PDF & Multilingual TrueType Unicode Engine (`PdfDocument`, `PdfFont`, `FontRegistry`, `PdfImage`, `PdfLayoutDocument`)**
  - Native `%PDF-1.4` binary writer with byte-exact `xref`, `FlateDecode` (`ZLibStream`), top-down vector/text `PdfPageCanvas`, and low-allocation stream emitters.
  - Big-Endian TrueType (`.ttf` / `.ttc`) binary parser (`head`, `hhea`, `maxp`, `hmtx`, `cmap` Format 4 & 12, `name`, `OS/2`), Unicode NFC normalization, `/Type0` + `/CIDFontType2` + `/ToUnicode` CMap for lossless Vietnamese, Chinese, and European copy-paste.
  - Thread-safe `FontRegistry` with per-character fallback chains and recursive composite-glyph TrueType subsetting (`glyf`/`loca`).
  - Pure C# JPEG (`DCTDecode`) and PNG (RGB/Gray + `/SMask` alpha transparency) image decoding.
  - Glyph-accurate multilingual word wrapper (`PdfTextWrapper`) and multi-page layout engine (`PdfLayoutDocument`, `PdfTable`) with repeating headers and page numbering.

- **Unified Excel-to-PDF Bridge (`ExcelToPdfConverter`, `RenderedWorkbook.ToPdf`)**
  - Full `styles.xml` and `theme1.xml` resolver supporting 3-mode colors (`RGB`, `Theme+Tint` HSL, 64-color legacy `Indexed`), `<cellStyleXfs>` inheritance, borders (`thin`/`medium`/`thick`/`double`/`dashed`/`dotted`), alignments, and 4-section Excel `numFmt` formatting.
  - Worksheet grid, merged cell perimeter borders, `drawing*.xml` anchored image rendering, `A4`/custom `PaperSize`, `Portrait`/`Landscape`, `FitToPagesWide`, `SheetName`/`SheetIndex` selection, `WrapOverflowingCells`, repeating `Print_Titles`, and `&L`/`&C`/`&R` headers/footers.
  - In-memory `ExcelFormulaEvaluator` supporting arithmetic, comparisons, cross-sheet references, sparse whole-column ranges, circular-reference guards, and 16 core functions (`SUM`, `COUNT`, `COUNTA`, `AVERAGE`, `MIN`, `MAX`, `PRODUCT`, `SUBTOTAL`, `ROUND`/`UP`/`DOWN`, `ABS`, `INT`, `MOD`, `IF`, `IFERROR`).

- **Quality, Benchmarks & Documentation**
  - 138 automated xUnit tests covering Golden Excel samples, Unicode subsetting, 5,000-row stress tests, 32-thread parallel determinism, and `vi-VN` comma-decimal locale safety.
  - Zero-dependency benchmark harness (`benchmarks/SheetPdf.Benchmarks`) verified up to 100,000 Excel rows and 20,000 PDF rows (890 pages).
  - Cross-platform GitHub Actions CI (`windows-latest` + `ubuntu-latest`) and architecture walkthrough (`docs/ARCHITECTURE.md`).
