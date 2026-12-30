# SheetPdf Technical Specification (`SPEC.md`)

**Status:** Draft v0.1 (Phase 0 Locked)  
**Target Framework:** `.NET 10` (`net10.0`)  
**External Dependencies:** `0` (100% Pure C# BCL only)  
**License:** MPL-2.0 (starting `v1.1.0`; `v1.0.0` was MIT)

---

## 1. Design Principles

1. **Zero External Dependencies:** Only .NET Base Class Library (`System.IO.Compression`, `System.Xml`, `System.Text`, `System.Buffers`, etc.). No SkiaSharp, no GDI+, no native C/C++ bindings, no LibreOffice.
2. **One Template, Two Outputs:** Render a single `.xlsx` business template into `.xlsx` and/or `.pdf` from the same data model.
3. **Production-First Fidelity:** Generated `.xlsx` files must open in Microsoft Excel with **zero repair warnings**. Generated `.pdf` files must render crisply and support accurate Unicode text copy/search in Chrome, Adobe Acrobat, and Foxit.
4. **High-Concurrency Ready:** Compiled templates (`CompiledSheetTemplate`) are immutable and thread-safe, eliminating cold-start warmup lag and reducing memory allocation under concurrent web API load.
5. **Scope Firewall:** Focus on the core 80% of enterprise documents (invoices, statements, bilingual finance/operations reports, structured Excel imports). Non-goals are tracked in [`ROADMAP.md`](./ROADMAP.md).
6. **Culture-Invariant & Secure by Default:**
   - All internal OpenXML and PDF numeric/coordinate formatting and parsing must explicitly use `CultureInfo.InvariantCulture` (enforced at compile time via Roslyn `CA1304`/`CA1305` as errors) so servers running comma-decimal locales (`vi-VN`, `de-DE`, `fr-FR`) never emit corrupted XML or PDF streams.
   - All XML parsing must prohibit DTD/XXE (`DtdProcessing.Prohibit`, `XmlResolver = null`), and `.xlsx` archive extraction must enforce a configurable `MaxDecompressedBytes` cap (default `128 MB`) and `MaxRows` limit to prevent Zip-Bomb denial-of-service on web uploads.

---

## 2. Package & Module Architecture

Single NuGet package (`SheetPdf`), cleanly separated internally by namespace:

```text
src/SheetPdf/
├── OpenXml/        # .xlsx ZipArchive package reader/writer, XML parts, SharedStrings, Styles, Theme
├── Template/       # Template compiler, placeholder parser, cross-run replacement, row repeater, formatters
├── Import/         # Typed .xlsx -> List<T> / ImportResult<T> reader & header validator
├── Pdf/            # ISO 32000 PDF 1.4 binary writer, FlateDecode, JPEG/PNG embedding
│   └── Fonts/      # TrueType (.ttf/.ttc) binary parser, NFC normalizer, fallback chain, subsetter, CMap
├── Layout/         # Glyph-based word-wrap, multi-page table pagination, repeating headers, page numbers
└── Bridge/         # Excel-to-PDF layout & style bridge, 3-mode color resolver, mini formula evaluator
```

---

## 3. Template Engine Specification (`v0.1.0`)

### 3.1 Placeholder Syntax

Default syntax uses double curly braces `{{...}}`:

| Construct | Example | Behavior |
|---|---|---|
| Simple property | `{{OrderCode}}` | Resolves top-level property or dictionary key |
| Nested path | `{{Customer.Address.City}}` | Traverses nested POCO properties or dictionaries |
| Formatter | `{{CreatedAt\|date:yyyy/MM/dd}}` | Formats value using named formatter + optional argument |
| Repeating table row | `{{Items.Name}}`, `{{Items.Qty}}` | Prefix `Items.` identifies collection property; repeats the row once per item (1 row/item in `v0.1.0`) |
| Row index helper | `{{Items.$index}}` | 1-based row number (`1, 2, 3, ...`) inside repeating rows |

#### Optional Aspose Smart Marker Compatibility
When `TemplateOptions.AllowSmartMarkers` is set to `true` (default: `false`), cells containing `&=Root.Property` (e.g., `&=Items.ProductName`) are normalized internally into `{{Root.Property}}` and executed through the exact same core pipeline.

### 3.2 Supported Data Models
- Strongly typed POCO classes and records
- Anonymous objects (`new { ... }`)
- `IDictionary<string, object?>` / `Dictionary<string, object?>`
- Nested combinations of the above (e.g., POCO containing `List<Dictionary<string, object?>>`)

### 3.3 Cross-Run Rich Text Reconstruction
Microsoft Excel frequently splits a single placeholder across multiple `<r>` (rich text run) nodes in `xl/sharedStrings.xml` when users apply partial formatting or edit text.

Engine behavior:
1. Extract only primary `<t>` elements inside each `<si>`, explicitly ignoring East Asian phonetic elements (`<rPh>`, `<phoneticPr>`).
2. Concatenate all `<t>` text into a logical string with a character-offset map pointing back to each `<r>` node.
3. Match placeholders against the logical string.
4. Insert resolved text into the run owning the first identifier character inside the placeholder (preserving intended `<rPr>` bold/italic/color styling), trim consumed characters from subsequent runs, drop empty runs, and apply `xml:space="preserve"` whenever leading or trailing whitespace is present.

### 3.4 Native Excel Data Type Preservation
- **Pure single-placeholder cell** (e.g., cell contains only `{{Items.Amount}}` with no text-forcing formatter):
  - `int`, `long`, `decimal`, `double`, `float` $\rightarrow$ written as native numeric `<c s="..."><v>1500000</v></c>` (no `t="s"` attribute) so `=SUM(...)` works without "Number Stored as Text" warnings.
  - `DateTime`, `DateOnly` $\rightarrow$ written as native Excel OADate serial number while keeping the template cell's `StyleIndex` (`s`).
  - `bool` $\rightarrow$ written as `t="b"` (`0`/`1`).
  - `null` $\rightarrow$ clears cell value while retaining cell styling and borders.
- **Mixed-text cell or text-formatter cell** (e.g., `"Total: {{Total|currency}} VND"` or `{{Total|vi_words}}`): written as string / rich text.

### 3.5 Row Repeating, Empty Collections & OpenXML Integrity
When a template row expands from `1` row to `N` rows (`delta = N - 1`):
1. Shift all subsequent `<row r="...">` and `<c r="...">` cell coordinates by `delta`.
2. Update `<dimension ref="..."/>`.
3. Shift `<mergeCell ref="..."/>` ranges below the table, and duplicate intra-row merges across all `N` repeated rows.
4. Rewrite formulas:
   - Intra-row formulas (e.g., `=C5*D5`) adjust row numbers for each repeated row (`=C6*D6`, ...).
   - Aggregate formulas referencing the template row (e.g., `=SUM(E5:E5)`, `=COUNT(A5:A5)`) expand to the full generated range (`=SUM(E5:E14)`).
   - Formulas below the table shift row references by `delta`.
   - **Clear stale error & cached values:** Whenever a formula cell is copied or rewritten, strip any template-time error type attribute (e.g., `t="e"` caused by `#VALUE!` on text placeholders) and remove the stale cached `<v>` element so Excel recalculates cleanly.
5. Shift `_xlnm.Print_Area` defined names and drawing anchors (`xl/drawings/drawing*.xml`) located below the repeating table.
6. Remove `xl/calcChain.xml` (along with its entries in `[Content_Types].xml` and `xl/_rels/workbook.xml.rels`) and set `<calcPr fullCalcOnLoad="1"/>` so Microsoft Excel opens with zero repair warnings and recalculates all formulas automatically.

#### Empty Collections & Missing Properties
- `TemplateOptions.EmptyCollectionBehavior`:
  - `KeepBlankRow` *(default)*: keeps the single template row with placeholders cleared so aggregate formulas like `=SUM(F10:F10)` stay valid (`0`) without turning into `#REF!`.
  - `RemoveRow`: removes the template row (`delta = -1`) and rewrites single-row aggregate formulas referencing only that row to `0`.
- `TemplateOptions.MissingPropertyBehavior`:
  - `Empty` *(default)*: replaces missing/unresolved placeholders with empty string.
  - `KeepPlaceholder`: leaves the original `{{...}}` token untouched.
  - `Throw`: throws `TemplateBindingException` (recommended for strict development/CI mode).

### 3.6 Built-in Formatters
- `date:<format>` — e.g., `{{Date|date:dd/MM/yyyy}}`, `{{Date|date:yyyy/MM/dd}}`
- `number:<format>` — e.g., `{{Qty|number:#,##0.00}}`
- `currency[:culture]` — formatted currency number (defaults to `#,##0`)
- `vi_words` — Vietnamese number-to-words (e.g., `1500000` $\rightarrow$ `"Một triệu năm trăm nghìn đồng"`)
- `en_words` — English number-to-words
- Custom extensibility via `ITemplateFormatter` registered in `TemplateOptions`.

### 3.7 Hybrid Overrides & Multi-Sheet Behavior
To support legacy enterprise forms where fixed header cells hold static placeholders (e.g., `XXX`, `YYYY/MM`):
- `Render(...)` processes **all worksheets** in the workbook by default (or specific sheets via `TemplateOptions.SheetNames`).
- `.SetCell("B2", value)` / `.SetCell(row, col, value)` targets the **first worksheet** by default.
- `.SetCell(sheetName, "B2", value)` / `.SetCell(sheetName, row, col, value)` targets a specific named worksheet.
- `.ReplaceText("YYYY/MM", "2026/12")` replaces static text across all sheets (or a named sheet via overload).

---

## 4. Enterprise Excel Import Specification (`v0.1.0`)

Designed for real multi-row enterprise upload templates (bilingual headers + sample hint rows + leading-zero codes):

- `HeaderRow` (1-based, default `1`): row containing column names matched against POCO properties or `[ExcelColumn("...")]` attributes.
- `DataStartRow` (1-based, default `HeaderRow + 1`): skips sample/instruction rows (e.g., a row 3 example/instruction line).
- `SheetName` / `SheetIndex`: select target worksheet (defaults to first sheet).
- `ValidateHeadersAgainst(templatePath/stream)`: verifies uploaded spreadsheet headers match an expected template before row parsing.
- **Leading-Zero Safety:** String-typed properties always preserve exact text (e.g., `"0800"`, `"001234"`, tax IDs, phone numbers).
- **Date Parsing:** Transparently handles both Excel numeric OADate serial values and formatted date strings (`yyyy/MM/dd`, `dd/MM/yyyy`, ISO `yyyy-MM-dd`).
- **Non-Throwing Structured Diagnostics:** `ImportResult<T>` returns valid `Rows` plus per-cell `Errors` containing `RowNumber`, `ColumnName`, `CellAddress`, `RawValue`, and `Message`.

### 4.1 Template-Free Code-First Excel Export (`v0.1.0`)
- `ExcelExporter.Write<T>(rows, filePath/stream)` & `WriteToBytes<T>(rows)` plus multi-sheet `ExcelExporter.WriteSheets(...)` generate valid `.xlsx` workbooks directly from POCOs, records, anonymous objects, or dictionaries with zero template file required.
- Reuses `[ExcelColumn]` metadata (`Name`, `ColumnIndex`, `DateFormat`, `Ignore`), auto-fits columns (accounting for wide CJK glyphs), preserves leading-zero strings via `@` text format (`numFmtId="49"`), applies clean enterprise header/border styling, freezes Row 1, and enables AutoFilter.

---

## 5. Pure C# PDF & TrueType Unicode Specification (`v0.2.0`)

### 5.1 PDF Core (ISO 32000 / `%PDF-1.4`)
- Strict binary writer tracking exact byte offsets for the `xref` table and `trailer`.
- Content stream compression via `System.IO.Compression.ZLibStream` (`/Filter /FlateDecode`).
- Vector primitives: lines, rectangles, solid/dashed borders, RGB fill/stroke colors, clipping paths.
- Images:
  - **JPEG:** Direct stream embedding (`/Filter /DCTDecode`, zero re-encoding).
  - **PNG:** Pure C# chunk/IDAT decoder separating RGB payload and alpha channel (`/SMask`).

### 5.2 TrueType (`.ttf` & `.ttc`) Engine & Multilingual Support
1. **Binary Tables:** Big-Endian reader for `ttcf` (TrueType Collection header), `head`, `hhea`, `maxp`, `hmtx`, `cmap` (Format 4 BMP + Format 12 Full Unicode), `name`, `OS/2`, `loca`, `glyf`.
   - OpenType CFF (`OTTO` header) is detected explicitly and rejected with a clear message (tracked in `ROADMAP.md`).
2. **Unicode NFC Normalization:** All input strings are normalized with `NormalizationForm.FormC` prior to glyph lookup to prevent broken Vietnamese combining marks (NFD).
3. **PDF Font Embedding:** `/Type0` composite font with `/CIDFontType2`, `/Identity-H` encoding, `/W` width array from `hmtx`, and complete `/ToUnicode CMap` for 100% accurate Vietnamese, Traditional/Simplified Chinese, and European text copy/search.
4. **Font Fallback Chain:** Configurable fallback list (e.g., `Calibri` / `Times New Roman` $\rightarrow$ CJK fallback such as `Microsoft JhengHei` / `PMingLiU` / `NotoSansTC`) resolved per glyph when primary `cmap` maps to glyph `0` (`.notdef`).
5. **Font Subsetting:** Extracts minimal `glyf`/`loca` tables containing only used glyphs **plus recursively resolved component glyphs of composite glyphs** (required for Vietnamese diacritics and Adobe Acrobat validation), keeping multilingual PDFs compact (~30–100 KB instead of 15–25 MB).
6. **Cross-Platform Font Registration (`FontRegistry`):** Because minimal Linux/Alpine Docker containers ship without system fonts, callers can register custom fonts via `FontRegistry` (`AddFont(filePath)`, `AddFont(stream)`, `AddDirectory(folderPath)`, `SetFallbackOrder(...)`) passed through `PdfExportOptions.Fonts`, with optional OS font-directory discovery as fallback.

### 5.3 Layout & Pagination Engine
- Glyph-accurate word wrapping using real `hmtx` advance widths.
- Automatic multi-page table splitting with repeating header rows (`RepeatHeader`).
- Running headers/footers with `Page X / Y` tokens.
- Trailing blank page prevention.

---

## 6. Unified Excel-to-PDF Bridge (`v0.3.0`)

- **3-Mode Color Resolution:** Direct `rgb`, `theme` + `tint` (parsed from `xl/theme/theme1.xml`), and legacy `indexed` palette.
- **Grid Geometry:** Accurate conversion of Excel column character widths and row heights (`pt`), merged cell rectangles, borders (`thin`, `medium`, `thick`, `dashed`, `dotted`), alignment (`left`/`center`/`right`, `top`/`middle`/`bottom`, `wrapText`), and `drawing1.xml` image anchors.
- **Print-Ready Page Setup:** Honors `PaperSize` (A4, Letter), `Orientation` (Portrait/Landscape), margins, `CenterHorizontally`, `printTitleRows`, and `FitToPagesWide = 1` / `FitToPagesTall = 0` automatic horizontal scaling.
  - *OOXML Schema Note:* Per ISO/IEC 29500-1 §18.3.1.64, fit-to-page scaling is enabled by `<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>`; when active, omitted `fitToWidth` or `fitToHeight` attributes on `<pageSetup>` default to `1` (whereas `0` denotes unconstrained/automatic).
- **Mini Formula Evaluator:** Evaluates in-scope formulas (`SUM`, `COUNT`, `AVERAGE`, `+`, `-`, `*`, `/`, cell & range refs) in memory before PDF rendering so `.ToPdf()` displays exact totals even without opening the intermediate `.xlsx` in Microsoft Excel.

---

## 7. Public C# API Surface

All primary entry points support **`filePath` (`string`)**, **`Stream`**, and **`byte[]`** overloads for zero-temp-file ASP.NET Core / web API integration.

```csharp
using SheetPdf;

// 1. One-shot or compiled template rendering (filePath, Stream, or byte[])
CompiledSheetTemplate template = SheetTemplate.Compile("invoice.xlsx", new TemplateOptions
{
    AllowSmartMarkers = false, // Set true for Aspose &=Root.Field compatibility
    EmptyCollectionBehavior = EmptyCollectionBehavior.KeepBlankRow,
    MissingPropertyBehavior = MissingPropertyBehavior.Empty
});

RenderedWorkbook doc = template.Render(data)
    .SetCell("B2", "HQ-01")                // First worksheet
    .SetCell("Summary", "C4", 2026)        // Named worksheet overload
    .ReplaceText("YYYY/MM", "2026/12");

doc.ToExcel("output.xlsx");
doc.ToExcel(outputStream);
byte[] xlsxBytes = doc.ToExcelBytes();

var fonts = new FontRegistry()
    .AddFont("fonts/NotoSans-Regular.ttf")
    .AddFont("fonts/NotoSansTC-Regular.ttf")
    .SetFallbackOrder("Noto Sans", "Noto Sans TC");

doc.ToPdf("output.pdf", new PdfExportOptions
{
    PaperSize = PaperSize.A4,
    FitToPagesWide = true,
    Fonts = fonts
});
byte[] pdfBytes = doc.ToPdfBytes();

// 2. Enterprise Excel Import (filePath, Stream, or byte[])
ImportResult<LeaveRow> imported = ExcelImporter.Read<LeaveRow>(uploadStream, new ExcelImportOptions
{
    SheetName = "Data",
    HeaderRow = 2,
    DataStartRow = 4,
    TemplatePathForHeaderValidation = "template.xlsx"
});

// 3. Code-first PDF generation (v0.2.0)
PdfDocument.Create(pdf => { /* fluent document builder */ }).Save("report.pdf");
```

---

## 8. Verification Standard

Every release milestone must pass:
1. Automated xUnit regression suite (`dotnet test` with zero warnings, `TreatWarningsAsErrors`, and zero external dependencies in `SheetPdf`), including:
   - Golden sample metadata hygiene checks (zero workstation/company traces).
   - Synthetic XML edge-case tests: placeholders split mid-token across multiple `<r>` runs (`{{`, `Customer.`, `Name}}`), East Asian `<rPh>`/`<phoneticPr>` nodes, empty collections (`Count == 0`), and `t="e"` / `#VALUE!` formula cleanup.
2. Synthetic Golden Samples in `samples/golden/`:
   - `01_invoice_vat.xlsx` (A4 Portrait — logo, bilingual CN/VI/EN, merge, split rich-text runs, `=C*D`, `=SUM`, `vi_words`, signature block)
   - `02_report_multipage.xlsx` (A4 Landscape — 80+ rows, bilingual 2-line headers, Vietnamese names, wrap text, `FitToPagesWide = 1`, repeating header, `SUM`/`COUNT`, `Page X / Y`)
   - `03_import_cases.xlsx` (Multi-row bilingual header + Sample hint row, serial & string dates, leading-zero strings `"0800"`, negative decimals, blank cells)
3. Manual verification:
   - `.xlsx` opened in real **Microsoft Excel** with 0 Repair prompts and live formula recalculation.
   - `.pdf` opened in **Chrome**, **Adobe Acrobat**, and **Foxit** verifying layout, Vietnamese/CJK Unicode copy-paste, file size, and A4 Print Preview.
