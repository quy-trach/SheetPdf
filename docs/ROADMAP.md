# SheetPdf Roadmap & Scope Firewall (`ROADMAP.md`)

SheetPdf follows a strict **Scope Firewall**: excel at the core **80% of real-world enterprise documents and reports** before considering complex edge cases.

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
- Enterprise `ExcelImporter.Read<T>` with multi-row headers, `DataStartRow`, header validation, leading-zero safety, and structured `ImportResult<T>`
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

### `v1.0.0` — Phase 4: Production Hardening, NuGet & Real-World Migration
- Cross-platform GitHub Actions CI (Windows + Ubuntu Linux)
- Performance & memory benchmarks
- International English documentation & usage samples
- Real-world ASP.NET Core production validation & migration benchmark
- Official NuGet.org release (`dotnet add package SheetPdf`)

---

## Scope Firewall — Explicitly Post-`v1.0.0` (Deferred)

The following items are **intentionally excluded** from `v0.1.0`–`v1.0.0` to keep the core fast, reliable, and maintainable:

| Feature | Target Horizon | Rationale |
|---|---|---|
| Multi-row Block Repeat (`{{#Items}}...{{/Items}}` / payslip cloning) | `v1.1+` | Complex multi-row merge/formula cloning; 1-row-per-item covers ~85% of reports first |
| Annotated Excel Error-Report Exporter (highlight invalid import cells in red) | `v1.1+` | Builds cleanly on top of `ImportResult<T>` once core is stable |
| OpenType CFF (`.otf` / `OTTO`) font parser | `v1.2+` | TrueType (`.ttf`/`.ttc`) covers Windows, Linux, and Noto/Google fonts |
| Conditional formatting evaluation | `v1.2+` | Non-essential for standard template reports |
| Charts (2D/3D) & Sparklines | Backlog | High rendering complexity; outside core document firewall |
| PivotTables & Slicers | Backlog | Analytical Excel feature, not transactional document generation |
| VBA Macros (`.xlsm`) | Out of Scope | Security risk & incompatible with pure document generation |
| Legacy binary Excel (`.xls` BIFF8) | Out of Scope | Obsolete format; `.xlsx` (OOXML) is universal |
| Full Excel formula engine (`VLOOKUP`, `XLOOKUP`, array formulas) | Backlog | Only core report aggregates (`SUM`, `COUNT`, `AVERAGE`, arithmetic) are needed in `v1.0` |
| Password-encrypted `.xlsx` / PDF digital signatures | Backlog | Dedicated cryptography scope for future minor releases |
