# SheetPdf Roadmap & Scope Firewall (`ROADMAP.md`)

SheetPdf follows a strict **Scope Firewall**: excel at the core **80% of real-world business documents and reports** before considering complex edge cases.

---

## Release Milestones

### `v0.0.1` — Phase 0: Foundation & Specification
- [x] `.NET 10` zero-dependency solution scaffold & CI architecture test
- [x] Technical specification (`SPEC.md`), roadmap (`ROADMAP.md`), execution plan (`PLAN.md`)
- [x] 3 real Microsoft Excel Golden Samples in `samples/golden/`

### `v0.1.0` — Phase 1: Pure C# Excel Engine (0 Dependencies)
- OpenXML `.xlsx` reader/writer (`ZipArchive` + `System.Xml`)
- Immutable compiled template blueprint (`SheetTemplate.Compile`)
- Single-cell binding, cross-run Rich Text reconstruction, native Number/Date/Bool preservation
- Hybrid overrides (`.SetCell`, `.ReplaceText`) & optional Aspose Smart Marker (`&=...`) compatibility
- 1-row-per-item table repeating, merge shifting, formula shifting & `SUM`/`COUNT` range expansion, `calcChain.xml` cleanup
- Built-in formatters (`date`, `number`, `currency`, `vi_words`, `en_words`) & `ITemplateFormatter`
- Structured `ExcelImporter.Read<T>` with multi-row headers, `DataStartRow`, header validation, leading-zero safety, and structured `ImportResult<T>`
- Template-free code-first `ExcelExporter.Write<T>` & multi-sheet `WriteSheets` (auto-fit columns, styled headers, freeze pane, AutoFilter, native Excel types)

### `v0.2.0` — Phase 2: Pure C# PDF Engine + Multilingual TrueType Unicode
- ISO 32000 `%PDF-1.4` writer, `xref`, `FlateDecode` (`ZLibStream`)
- TrueType `.ttf` & `.ttc` binary reader, Unicode NFC normalization, `/CIDFontType2` + `/ToUnicode CMap`
- Font fallback chain (Latin/Vietnamese + CJK) & glyph subsetting (with composite glyph resolution)
- JPEG (`DCTDecode`) & PNG (RGB + `/SMask`) image embedding
- Glyph-accurate word-wrap, multi-page tables, repeating headers, `Page X / Y`, zero trailing blank pages

### `v0.3.0` — Phase 3: Unified 2-in-1 Bridge (Excel $\rightarrow$ PDF)
- Full `styles.xml` + `theme1.xml` 3-mode color resolver (`RGB`, `Theme+Tint`, `Indexed`)
- Column width, row height, merged cells, borders, alignment, and `drawing1.xml` image bridge
- Print-ready `PageSetup` (`A4`, `Portrait`/`Landscape`, `FitToPagesWide = 1`, `printTitleRows`)
- In-memory mini formula evaluator (`SUM`, `COUNT`, `AVERAGE`, `+ - * /`) for direct `.ToPdf()`
- Unified `.ToExcel()` / `.ToPdf()` pipeline

### `v1.0.0` — Phase 4: Hardening, NuGet & Real-World Migration (Shipped)
- Cross-platform GitHub Actions CI (Windows + Ubuntu Linux)
- Performance & memory benchmarks
- International English documentation & usage samples
- Real-world ASP.NET Core validation & migration benchmark
- Official NuGet.org release (`dotnet add package SheetPdf`)

### `v1.1.0` & `v1.1.1` — Phase 5: Large-Sheet Streaming, Multi-Row Blocks & `.NET 8` Multi-Targeting (Shipped)
- Dynamic `CellStyle`, single-source `styles.xml` composer, AutoFit (CJK/Vietnamese/Roman-numeral widths), and DOM-free streaming worksheet flush
- Multi-row repeating template blocks (`{{#Collection[:pagebreak]}}...{{/Collection}}`), `PdfPageCanvas.DrawTextInBox`, horizontal `<rowBreaks>`, and `FitPageBreakSectionsToOnePage`
- Dual-target `net8.0;net10.0` NuGet package under `MPL-2.0` licensing
- Linear-time (`O(N)`) row/merge scans and per-render PDF text measurement caching (`v1.1.1`)

### `v1.2.0` — Phase 6: Modular Refactoring & Expanded Formula Evaluation (Planned)
- `Step 6.0`: One-way layer dependency checks in `ArchitectureTests` and incremental splitting of oversized internal files (`>800` lines)
- `Step 6.1`: Typed `FormulaValue` evaluator (number, text, boolean, error) supporting string-returning `IF`/`IFERROR` and an expanded set of common worksheet functions
- `Step 6.2`: Measured PDF/Excel throughput improvements and `v1.2.0` release verification on Windows and Linux

---

## Scope Firewall — Explicitly Deferred

The following items are **intentionally deferred or out of scope** to keep the core small, reliable, and maintainable:

| Feature | Target Horizon | Rationale |
|---|---|---|
| Annotated Excel Error-Report Exporter (highlight invalid import cells in red) | `v1.2+` | Builds cleanly on top of `ImportResult<T>` once core refactoring is settled |
| OpenType CFF (`.otf` / `OTTO`) font parser | `v1.2+` | TrueType (`.ttf`/`.ttc`) covers Windows, Linux, and Noto/Google fonts |
| Conditional formatting evaluation | `v1.2+` | Non-essential for standard template reports |
| Charts (2D/3D) & Sparklines | Backlog | High rendering complexity; outside core document firewall |
| PivotTables & Slicers | Backlog | Analytical Excel feature, not transactional document generation |
| VBA Macros (`.xlsm`) | Out of Scope | Security risk & incompatible with pure document generation |
| Legacy binary Excel (`.xls` BIFF8) | Out of Scope | Obsolete format; `.xlsx` (OOXML) is universal |
| Full Excel formula engine (`VLOOKUP`, `XLOOKUP`, array formulas) | Backlog | `v1.0`–`v1.1` cover 16 core numeric functions; `v1.2` expands typed values and common logic/text functions; lookup/array engines remain deferred |
| Password-encrypted `.xlsx` / PDF digital signatures | Backlog | Dedicated cryptography scope for future minor releases |
