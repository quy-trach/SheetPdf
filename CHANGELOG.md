# Changelog

All notable changes to **SheetPdf** are documented in this file.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

---

## [1.1.1] - 2026-12-31

Scalability, AutoFit accuracy, and multi-page form layout hardening based on large-sheet stress testing.

### Added

- **`PdfExportOptions.FitPageBreakSectionsToOnePage`:** Optional per-section vertical scaling for worksheets with explicit horizontal page breaks (`<rowBreaks>` / `{{#Collection:pagebreak}}`), preventing tall individual form blocks from spilling trailing rows (such as totals or signature blocks) onto an extra orphan page.

### Fixed

- **Eliminated `O(N^2)` row scanning in `TableRowRepeater`:** Materialize worksheet rows once per pass (refreshing only when a table actually expands) and skip rows already emitted by `MultiRowBlockRepeater`, preventing hangs on sheets expanded to tens or hundreds of thousands of rows.
- **Eliminated redundant block rescanning in `MultiRowBlockRepeater`:** Advance `scanStartRowIndex` past newly emitted block rows instead of rescanning from row 0.
- **Indexed merged cells by row in `WorksheetAutoFitter`:** Replaced linear `O(C * M)` merge range scans with a row-indexed lookup (`O(1)` per cell) during `AutoFitColumns` and `AutoFitRows`.
- **Fixed `AutoFitColumns` width for unwrapped multi-line text and wide Roman numerals:** Only split width measurement on `\n` when `WrapText` is enabled (matching Excel's single-line rendering for unwrapped strings containing `\n`), and widened glyph width estimates for full-width Roman numerals (`Ⅰ`, `Ⅱ`, `Ⅲ`, `Ⅳ`, `U+2160..U+218F`).
- **Optimized large Excel-to-PDF rendering in `ExcelWorksheetPdfRenderer`:** Added bounded per-render text measurement and word-wrap caches plus `O(1)` column index lookups (`ColIndexByCol`).

---

## [1.1.0] - 2026-12-30

Multi-targeting `.NET 8 LTS` and `.NET 10`, dynamic Excel styling and AutoFit, streaming flush for large patched sheets, wrapped PDF text boxes, horizontal page breaks, multi-row repeating template blocks, and license update to `MPL-2.0` — still pure C# with no external dependencies.

### Changed

- **License updated to `MPL-2.0`:** Starting with `v1.1.0`, SheetPdf is licensed under the Mozilla Public License 2.0 (`v1.0.0` remains MIT). Closed-source and commercial applications can continue referencing the NuGet package normally, while modifications to SheetPdf source files must be shared under `MPL-2.0`.

### Added

- **Multi-Targeting `.NET 8 LTS` & `.NET 10` (`net8.0;net10.0`)**
  - Single NuGet package shipping `lib/net8.0` and `lib/net10.0` assemblies, with CI running the test suite on both runtimes.
- **Dynamic Excel Styling & AutoFit (`CellStyle`, `DynamicStyleComposer`, `WorksheetAutoFitter`)**
  - Added fluent `RenderedWorkbook` APIs: `SetCell(row, col, value, style)`, `SetCell(CellAddress, value, style)`, `SetCell(sheetName, cellAddress, value, style)`, `SetCellStyle(...)`, `SetRangeStyle(...)`, `SetColumnWidth(...)`, `SetRowHeight(...)`, `AutoFitColumns(...)`, and `AutoFitRows(...)`.
  - Single-source `xl/styles.xml` composer deduplicating fonts, fills, borders, custom number formats, and `cellXfs` while inheriting unspecified attributes from template styles.
- **Streaming Worksheet Flush (`WorksheetPatchBuffer`, `WorksheetStreamingSerializer`)**
  - Buffered cell edits, dynamic styles, column widths, row heights, and page breaks flush directly through a streaming `XmlWriter` without building `XDocument` DOM nodes for patched cells.
  - Added compiled expression getters in `DataBinder`, pre-parsed `TemplateRowPlan` in `TableRowRepeater`, cached column address lookup in `CellAddress`, streaming `SharedStringTable` serialization, and configurable `TemplateOptions.CompressionLevel` (default `CompressionLevel.Fastest`).
  - Synthetic 9,000 × 87 (783,174 cells) dynamic report benchmark completes in 554 ms (5.62 MB `.xlsx`).
- **Wrapped & Clipped PDF Text Boxes (`PdfPageCanvas.DrawTextInBox`, `MeasureTextBoxHeight`)**
  - Glyph-accurate word and long-token/CJK wrapping, horizontal & vertical alignment (`PdfVerticalAlignment`), and optional PDF rectangular clipping (`re W n`) across Standard-14, single TrueType, fallback chain, and `FontRegistry` overloads.
- **Horizontal Page Breaks (`AddHorizontalPageBreak`, `<rowBreaks>`)**
  - Emits valid OOXML `<rowBreaks>` in schema order, shifts existing manual page breaks during row expansion, and honors `<rowBreaks>` in `ExcelWorksheetPdfRenderer` pagination.
- **Multi-Row Repeating Form Blocks (`MultiRowBlockRepeater`)**
  - Expands `{{#Collection}}` and `{{#Collection:pagebreak}}` ... `{{/Collection}}` blocks with nested single-row repeating tables, cloned merges, per-block formula & `Print_Area` updates, downstream range shifting (`<autoFilter>`, `<conditionalFormatting>`, `<dataValidations>`, `<hyperlinks>`, `<drawing>`), and cross-sheet formula shifting by exact net delta.

### Fixed

- Hardened `AutoFitColumns`/`AutoFitRows` style inheritance for overwritten XML cells, `BorderColor`-only recoloring, XML 1.0 control-character sanitization in `SharedStringTable`, `<col min="1" max="16384">` span lookups beyond column 512, and `ReplaceText` consistency with buffered cell patches.
- Hardened `MultiRowBlockRepeater` to continue scanning subsequent blocks after a missing block under `MissingPropertyBehavior.KeepPlaceholder` and to honor `MissingPropertyBehavior` on missing nested table collections.
- Isolated per-TFM test visual-check output directories (`net8.0` vs `net10.0`) to eliminate parallel multi-target test file locking in CI.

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
