# SheetPdf Execution Plan & Progress Tracker (`PLAN.md`)

**Pacing Baseline:** ~1.5–2 hours/day (~10–12 hours/week), including ~20% schedule buffer.  
**Estimated Time to `v1.0.0`:** ~9–10 weeks across 5 gated phases.

---

## 1. Milestone Summary

| Phase | Target Version | Duration (incl. buffer) | Release Gate (Definition of Done) | Status |
|---|---|---|---|---|
| **Phase 0** — Foundation & Spec | `v0.0.1` | 3–4 days | `dotnet test` green, 0 external deps, `SPEC`/`ROADMAP`/`PLAN`, 3 real Excel Golden Samples | Completed |
| **Phase 1** — Pure C# Excel Core | `v0.1.0` | 2.5 weeks (+3d buffer) | Golden `.xlsx` opens in Microsoft Excel with 0 Repair errors; live `SUM`/`COUNT`; Import passes 100% | Completed |
| **Phase 2** — Pure C# PDF + Unicode | `v0.2.0` | 3 weeks (+4d buffer) | Multilingual PDF (VI + Traditional CN + EN) renders & copies cleanly in Chrome, Adobe, Foxit; < 200 KB | Completed |
| **Phase 3** — Unified Excel $\rightarrow$ PDF Bridge | `v0.3.0` | 2 weeks (+3d buffer) | Single API emits `.xlsx` & `.pdf`; PDF matches $\ge 90\%$ of Excel A4 Print Preview | Completed |
| **Phase 4** — NuGet, CI & Migration | `v1.0.0` | 1.5 weeks | Win+Linux CI green, benchmarks published, production ASP.NET Core validation, NuGet release | Completed |
| **Phase 5** — Large-Sheet Throughput & Multi-Targeting | `v1.1.0` / `v1.1.1` | 1 week | Streaming 783k-cell flush, dynamic `CellStyle` & AutoFit, `DrawTextInBox`, `<rowBreaks>`, multi-row block repeat, `net8.0;net10.0` dual-target `.nupkg`, `O(N)` scalability fixes | Completed |
| **Phase 6** — Modular Architecture & Typed Formulas | `v1.2.0` | Iterative | One-way layer dependency test in `ArchitectureTests`, incremental split of `>800`-line files, typed `FormulaValue` evaluator passing on `net8.0` & `net10.0` | Planned |

---

## 2. Step-by-Step Checklist

### Phase 0 — Foundation & Specification (`v0.0.1`)
- [x] **Step 0.1:** Scaffold `SheetPdf.sln`, `src/SheetPdf` (`net10.0`, 0 deps), `tests/SheetPdf.Tests` (xUnit), `LICENSE`, `.gitignore`, zero-dependency architecture test.
- [x] **Step 0.2:** Configure `.gitattributes`, `.editorconfig`, `Directory.Build.props` (`TreatWarningsAsErrors`, analyzers), `.github/workflows/ci.yml` (Win + Linux), clean local Git user config, update NuGet metadata, write `docs/SPEC.md`, `docs/ROADMAP.md`, `docs/PLAN.md`, and `README.md`.
- [x] **Step 0.3:** Create and verify 3 real Microsoft Excel Golden Samples in `samples/golden/` (`01_invoice_vat.xlsx`, `02_report_multipage.xlsx`, `03_import_cases.xlsx`), sanitized with automated metadata hygiene tests.

### Phase 1 — Pure C# Excel Core (`v0.1.0`)
- [x] **Step 1.1 (OpenXML Anatomy):** `ZipArchive` `.xlsx` package loader/saver, `workbook.xml`, `sharedStrings.xml` (ignoring `<rPh>`/`<phoneticPr>`), `styles.xml`, `sheet*.xml`.
- [x] **Step 1.2 (Blueprint, Single Values & Rich Text):** `SheetTemplate.Compile`, Cross-Run Text Mapping, native Number/Date/Bool preservation, `xml:space="preserve"`, `.SetCell`, `.ReplaceText`, `AllowSmartMarkers` (`&=...`).
- [x] **Step 1.3 (Table Row Repeating & Formula Safety):** `{{Items.Field}}` row duplication, coordinate + `mergeCells` + `Print_Area` + `drawing1.xml` shifting, formula expansion (`=C5*D5`, `=SUM(E5:E5)`), `calcChain.xml` removal + `fullCalcOnLoad="1"`.
- [x] **Step 1.4 (Formatters & Structured Import):** `date`, `number`, `currency`, `vi_words`, `en_words`, `ITemplateFormatter`; `ExcelImporter.Read<T>` returning `ImportResult<T>`, `HeaderRow`/`DataStartRow`, `ValidateHeaders`, leading-zero preservation, dual date parsing.
- [x] **Step 1.5 (Template-Free Code-First Excel Export):** `ExcelExporter.Write<T>` & `WriteSheets` (`filePath`/`Stream`/`byte[]`), shared `[ExcelColumn]` metadata, automatic CJK/Vietnamese column auto-fit, styled header + thin grid borders, frozen header pane, AutoFilter, native Number/OADate/Text typing.

### Phase 2 — Pure C# PDF Core + Multilingual Unicode (`v0.2.0`)
- [x] **Step 2.1 (PDF Binary Skeleton):** `%PDF-1.4`, Object ID manager, byte-exact `xref`, `trailer`, `ZLibStream` (`FlateDecode`), vector primitives & ASCII text.
- [x] **Step 2.2 (`.ttf`/`.ttc` Reader & Unicode):** Big-Endian table parser (`ttcf`, `head`, `hhea`, `maxp`, `hmtx`, `cmap` 4/12, `name`, `OS/2`), Unicode NFC normalization, `/CIDFontType2` + `/ToUnicode CMap`.
- [x] **Step 2.3 (Font Fallback & Subsetting):** Fallback chain (Latin/VI $\rightarrow$ CJK) + minimal `glyf`/`loca` subsetter with recursive composite glyph resolution.
- [x] **Step 2.4 (Images & Layout Engine):** JPEG (`DCTDecode`), PNG (RGB + `/SMask`), glyph-based word-wrap, multi-page table pagination, repeating headers, `Page X / Y`, zero trailing blank pages.

### Phase 3 — Unified 2-in-1 Bridge (`v0.3.0`)
- [x] **Step 3.1 (Styles & Colors):** Full `styles.xml` + `theme1.xml` resolver (`RGB`, `Theme+Tint`, `Indexed`), borders, alignment, `wrapText`, `numFmt` formatting.
- [x] **Step 3.2 (Grid & PageSetup Bridge):** Column width & row height $\rightarrow$ `pt`, `mergeCells`, `drawing1.xml` images, `A4`, `Portrait`/`Landscape`, `FitToPagesWide = 1`, `printTitleRows`.
- [x] **Step 3.3 (Unified Pipeline & Mini Formula Evaluator):** End-to-end `.ToExcel()` / `.ToPdf()` with in-memory `SUM`, `COUNT`, `AVERAGE`, `+ - * /` evaluation.

### Phase 4 — Packaging, CI & Production Migration (`v1.0.0`)
- [x] **Step 4.1:** Automated 5,000-row & 32-thread concurrency/locale stress tests, 100k-row Excel & 20k-row PDF benchmark harness (`benchmarks/SheetPdf.Benchmarks`), PDF hot-path allocation optimization (-64% GC alloc / +37% speed), Win+Linux CI smoke & pack verification, international `README.md`, and `docs/ARCHITECTURE.md`.
- [x] **Step 4.2:** Real-world ASP.NET Core validation across 16 report templates (replaced commercial Excel/PDF engine, removed startup warmup & `SemaphoreSlim(3)` lock, added `PdfExportOptions.SheetIndex` & `WrapOverflowingCells` from live visual audit).
- [x] **Step 4.3:** Bump package version to `1.0.0`, author `CHANGELOG.md`, verify `SheetPdf.1.0.0.nupkg`, and tag `v1.0.0`.

### Phase 5 — Large-Sheet Throughput, Layout & `.NET 8` Multi-Targeting (`v1.1.0` / `v1.1.1`)
- [x] **Step 5.1 (Dynamic Excel Styling, AutoFit & Streaming Flush):** Added `CellStyle`, `DynamicStyleComposer`, `WorksheetPatchBuffer`, `WorksheetAutoFitter`, `WorksheetStreamingSerializer`, compiled `DataBinder` getters, `TemplateRowPlan`, and streaming `SharedStringTable` (783,174 dynamic cells in 554 ms); deep-audited and hardened in `5.1.1`.
- [x] **Step 5.2 (PDF Text Boxes, Page Breaks, Multi-Row Blocks & `.NET 8`):** Added `PdfPageCanvas.DrawTextInBox`/`MeasureTextBoxHeight`, `AddHorizontalPageBreak`/`<rowBreaks>` + PDF pagination support, `MultiRowBlockRepeater` (`{{#Collection[:pagebreak]}}...{{/Collection}}`), and `net8.0;net10.0` multi-targeting; deep-audited and hardened in `5.2.1` (169 tests passing on both `.NET 8` and `.NET 10`).
- [x] **Step 5.3 (Release `v1.1.0`):** Bump version to `1.1.0`, update `README.md`, `CHANGELOG.md`, `docs/PLAN.md`, verify dual-target `SheetPdf.1.1.0.nupkg`, and tag `v1.1.0`.
- [x] **Step 5.4 (Patch `v1.1.1` — Scalability, AutoFit & Page-Break Fit):** Eliminate `O(N^2)` row/merge scans in `TableRowRepeater`, `MultiRowBlockRepeater`, and `WorksheetAutoFitter`; fix unwrapped `\n` & Roman numeral AutoFit widths; add PDF text wrap/measure cache and `PdfExportOptions.FitPageBreakSectionsToOnePage` (173 tests passing on both `.NET 8` and `.NET 10`).

### Phase 6 — Modular Architecture & Typed Formula Engine (`v1.2.0`)
- [ ] **Step 6.0 (Architecture Guard & Incremental Modularization):** Add one-way layer dependency tests in `ArchitectureTests` (preventing `OpenXml` and `Pdf` internals from referencing `Template`, `Bridge`, `Import`, or `Export`), then split oversized internal files (`>800` lines) in small, reviewable steps starting with `ExcelFormulaEvaluator.cs`.
- [ ] **Step 6.1 (Typed `FormulaValue` & Common Functions):** Evolve `ExcelFormulaEvaluator` from nullable `double?` to a typed `FormulaValue` (number, text, boolean, empty/error) so string-returning `IF`/`IFERROR` and additional everyday worksheet functions evaluate cleanly during `.ToPdf()`.
- [ ] **Step 6.2 (Measured Performance & `v1.2.0` Release):** Profile large multi-thousand-row Excel-to-PDF workloads, apply only measured low-risk improvements, and verify zero-warning `net8.0;net10.0` builds and tests before tagging `v1.2.0`.

---

## 3. Schedule Slippage Playbook (Time-Box & Descope)

If a phase exceeds its allocated buffer (3–4 days), **do not slip indefinitely**. Keep the core intact and defer secondary items to a patch release (`v0.x.1`):

| Phase | Must Keep for Release | Defer to `v0.x.1` if Over Buffer |
|---|---|---|
| **Phase 1** | `{{...}}`, Rich Text, row repeat, `SUM` shifting, core Import (`HeaderRow`/`DataStartRow`) | `en_words`, `ValidateHeaders`, `drawing1.xml` anchor shifting |
| **Phase 2** | PDF core, `.ttf`/`.ttc` reader, NFC, `/ToUnicode`, images, multi-page table layout | **Defer CJK Font Subsetting to `v0.2.1`** (ship `v0.2.0` with full Latin/Vietnamese font embedding first) |
| **Phase 3** | `RGB`, `thin`/`medium` borders, `mergeCells`, `FitToPagesWide = 1`, `SUM`/`*` | Advanced `Theme+Tint`, rare borders (`double`/`dashDot`), exotic custom `numFmt` |

---

## 4. Risk Register & Mitigations

| # | Technical Risk | Plan A (Prevention) | Plan B (Fallback / Recovery) |
|---|---|---|---|
| **1** | Microsoft Excel shows "Repair" dialog on generated `.xlsx` | Strictly enforce OOXML element ordering (`sheetData` $\rightarrow$ `mergeCells` $\rightarrow$ `pageMargins` $\rightarrow$ `pageSetup` $\rightarrow$ `drawing`), remove `calcChain.xml` and all its refs | Diff extracted XML parts against original Golden Sample; verify in real Excel after every step |
| **2** | Adobe Acrobat rejects subsetted font (even if Chrome renders it) | Recursively include all component glyphs for TrueType composite glyphs (critical for Vietnamese accents) | Provide `SubsetFont = false` option for compact Latin fonts (<1 MB) while debugging font-specific quirks |
| **3** | User supplies `.otf` (CFF) instead of TrueType (`.ttf`/`.ttc`) | Inspect 4-byte SFNT signature (`0x00010000`/`ttcf` vs `OTTO`) at load time | Throw descriptive exception guiding user to `.ttf`/`.ttc` (CFF tracked in `ROADMAP.md`) |
| **4** | Direct `.ToPdf()` shows blank/`0` on formula cells | Implement in-memory Mini Formula Evaluator (`SUM`, `COUNT`, `AVERAGE`, `+ - * /`) in Step 3.3 | Retain existing cached `<v>` value for out-of-scope formulas |
| **5** | Excel-to-PDF text clipping or horizontal overflow | Compute wrapped row height directly from font `hmtx` metrics + safe padding (`2–3pt`); default `FitToPagesWide = 1` | Expose `MinRowHeight` / cell padding tuning options in `PdfExportOptions` |

---

## 5. Codebase Module Map (Fast Navigation Index)

| Area / Responsibility | Source File |
|---|---|
| Public assembly metadata | `src/SheetPdf/SheetPdfInfo.cs` |
| 1-based Excel cell coordinates & ranges (`$A$10`, `A1:F16`) | `src/SheetPdf/OpenXml/CellAddress.cs`, `CellRange.cs` |
| `.xlsx` ZIP package I/O, Zip-Bomb & XML XXE guards, `.rels` & `[Content_Types]` | `src/SheetPdf/OpenXml/XlsxPackage.cs`, `OpenXmlNamespaces.cs` |
| `sharedStrings.xml` plain & `<r>` rich-text reader/writer (`<rPh>` filtering) | `src/SheetPdf/OpenXml/SharedStringTable.cs` |
| `styles.xml` number/date format & `<cellStyleXfs>` inheritance resolver | `src/SheetPdf/OpenXml/StyleSheetInfo.cs` |
| Workbook sheet discovery (`VisibleWorksheets`) & typed cell value parser | `src/SheetPdf/OpenXml/WorkbookStructure.cs` |
| Public template options, `ITemplateFormatter`, built-in `date`/`number`/`currency`/`vi_words`/`en_words` | `src/SheetPdf/Template/TemplateOptions.cs`, `BuiltInFormatters.cs`, `NumberToWordsConverter.cs` |
| Reflection-cached POCO / record / anonymous / dictionary path resolver | `src/SheetPdf/Template/DataBinder.cs` |
| `{{Field\|fmt:arg}}` & Aspose Smart Marker (`&=...`) token parser | `src/SheetPdf/Template/PlaceholderParser.cs` |
| Cross-run `<r>` rich-text segment slicer & style-preserving replacer | `src/SheetPdf/Template/RichTextReplacer.cs` |
| Sorted OOXML cell writer, native Number/OADate/Bool typing, `calcChain` cleanup | `src/SheetPdf/Template/WorksheetMutator.cs` |
| Formula lexer/rewriter (`=D10*E10`, `=SUM(F10:F14)`, `Print_Area` shifting) | `src/SheetPdf/Template/FormulaShifter.cs` |
| Repeating table row expander (`mergeCells`, `<dimension>`, `drawing*.xml` anchors) | `src/SheetPdf/Template/TableRowRepeater.cs` |
| Public `SheetTemplate`, `CompiledSheetTemplate`, `RenderedWorkbook` | `src/SheetPdf/Template/SheetTemplate.cs` |
| Structured `.xlsx` importer (`[ExcelColumn]`, `ExcelImportOptions`, `ImportResult<T>`) | `src/SheetPdf/Import/ExcelColumnAttribute.cs`, `ExcelImportOptions.cs`, `ImportResult.cs`, `ExcelImporter.cs` |
| Template-free code-first `.xlsx` exporter (`ExcelExporter`, `ExcelExportOptions`, `ExcelSheetData`) | `src/SheetPdf/Export/ExcelExporter.cs`, `ExcelExportOptions.cs`, `ExcelSheetData.cs` |
| PDF public geometry, color, font, and metadata primitives | `src/SheetPdf/Pdf/PdfTypes.cs`, `PdfStandardFontMetrics.cs` |
| Culture-invariant PDF formatting & low-level ISO 32000 `%PDF-1.4` binary writer (`ZLibStream`, `xref`) | `src/SheetPdf/Pdf/PdfFormatting.cs`, `PdfWriter.cs` |
| Top-down PDF page drawing canvas & multi-page document builder | `src/SheetPdf/Pdf/PdfPageCanvas.cs`, `PdfDocument.cs` |
| Big-Endian TrueType (`.ttf`/`.ttc`) binary parser, SFNT extractor, and `cmap`/`hmtx` metrics | `src/SheetPdf/Pdf/Fonts/BigEndianReader.cs`, `TrueTypeTableDirectory.cs`, `TrueTypeParser.cs` |
| Public `PdfFont` Unicode API and ISO 32000 `/Type0` + `/CIDFontType2` + `/ToUnicode` CMap embedder | `src/SheetPdf/Pdf/Fonts/PdfFont.cs`, `PdfFontEmbedder.cs` |
| Cross-platform `FontRegistry`, per-rune fallback text segmenter, and recursive `glyf`/`loca` TrueType subsetter | `src/SheetPdf/Pdf/Fonts/FontRegistry.cs`, `TrueTypeSubsetter.cs` |
| Pure C# JPEG (`DCTDecode`) & PNG (`/SMask` alpha) image decoder and public `PdfImage` | `src/SheetPdf/Pdf/PdfImageDecoder.cs`, `PdfImage.cs` |
| Glyph-accurate multilingual word-wrap, multi-page table model, and flow layout engine | `src/SheetPdf/Layout/PdfTextWrapper.cs`, `PdfTable.cs`, `PdfLayoutDocument.cs` |
| Excel 3-mode color resolver (`rgb`, `theme+tint` HSL, 64-color `indexed`), full `styles.xml` reader, and `numFmt` display formatter | `src/SheetPdf/Bridge/ExcelThemeColors.cs`, `ExcelStyleModels.cs`, `ExcelStyleSheet.cs`, `ExcelValueFormatter.cs` |
| Public `PdfExportOptions`, worksheet grid/PageSetup/drawing geometry model, and multi-page Excel-to-PDF renderer | `src/SheetPdf/Bridge/PdfExportOptions.cs`, `ExcelWorksheetModel.cs`, `ExcelWorksheetPdfRenderer.cs` |
| In-memory Excel formula evaluator (`SUM`/`COUNT`/`AVERAGE`/`ROUND`/`IF`/arithmetic/cross-sheet) and public `ExcelToPdfConverter` | `src/SheetPdf/Bridge/ExcelFormulaEvaluator.cs`, `ExcelToPdfConverter.cs` |
| Dynamic Excel cell styling, single-source `styles.xml` composer, DOM-free patch buffer, AutoFit & streaming XML serializer | `src/SheetPdf/Template/CellStyle.cs`, `DynamicStyleComposer.cs`, `WorksheetPatchBuffer.cs`, `WorksheetAutoFitter.cs`, `WorksheetStreamingSerializer.cs` |
| Multi-row repeating template block expander (`{{#Collection[:pagebreak]}}...{{/Collection}}`) | `src/SheetPdf/Template/MultiRowBlockRepeater.cs` |
| Stress, 32-thread concurrency, and `vi-VN` culture-invariance test suite | `tests/SheetPdf.Tests/StressAndConcurrencyTests.cs` |
| Dynamic Excel style/AutoFit/streaming and PDF text-box/page-break/multi-block test suites | `tests/SheetPdf.Tests/DynamicExcelFeaturesTests.cs`, `PdfTextBoxAndMultiBlockTests.cs` |
| Zero-dependency benchmark runner (up to 100k Excel / 20k PDF rows) | `benchmarks/SheetPdf.Benchmarks/Program.cs` |
