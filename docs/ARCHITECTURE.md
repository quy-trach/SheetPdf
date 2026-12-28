# SheetPdf Architecture & Internals (`ARCHITECTURE.md`)

This document explains how SheetPdf's four zero-dependency subsystems fit together so contributors and maintainers can navigate, debug, and extend any layer safely.

---

## 1. High-Level System Overview

SheetPdf compiles into a single `.NET 10` assembly (`SheetPdf.dll`) with zero external NuGet or native binary dependencies. Every file format—ZIP/OpenXML, Big-Endian TrueType binary tables, PNG/JPEG image streams, and ISO 32000 PDF objects—is implemented directly on the .NET Base Class Library.

```mermaid
flowchart TB
    subgraph PublicAPI["Public Facade (namespace SheetPdf)"]
        ST["SheetTemplate\n(Compile / Render)"]
        EX["ExcelExporter\n(Write / WriteSheets)"]
        IM["ExcelImporter\n(Read<T>)"]
        CV["ExcelToPdfConverter\n(Convert)"]
        PD["PdfDocument / PdfLayoutDocument\n(Code-First PDF)"]
    end

    subgraph Core1["Core 1: Pure C# OpenXML Engine"]
        PKG["XlsxPackage\n(ZipArchive + XXE/ZipBomb Guards)"]
        SST["SharedStringTable & StyleSheetInfo"]
        TPL["TableRowRepeater + FormulaShifter\n+ RichTextReplacer + DataBinder"]
    end

    subgraph Core4["Core 4: Unified Excel-to-PDF Bridge"]
        THM["ExcelThemeColors + ExcelStyleSheet\n+ ExcelValueFormatter"]
        EVL["ExcelFormulaEvaluator\n(16 Functions + Sparse Ranges)"]
        MDL["ExcelWorksheetModel\n(Grid, Merges, Drawings, PageSetup)"]
        RND["ExcelWorksheetPdfRenderer\n(6-Layer Pagination & Drawing)"]
    end

    subgraph Core2["Core 2: TrueType Unicode Engine"]
        TTF["TrueTypeTableDirectory + TrueTypeParser\n(cmap 4/12, hmtx, name, OS/2)"]
        REG["FontRegistry\n(Thread-Safe Fallback Chain)"]
        SUB["TrueTypeSubsetter\n(Recursive Composite glyf/loca)"]
    end

    subgraph Core3["Core 3: ISO 32000 PDF Engine"]
        CVS["PdfPageCanvas & PdfTextWrapper"]
        IMG["PdfImageDecoder\n(JPEG DCTDecode + PNG /SMask)"]
        WRT["PdfWriter & PdfFontEmbedder\n(FlateDecode, CIDFontType2, ToUnicode, xref)"]
    end

    ST --> Core1
    EX --> Core1
    IM --> Core1
    ST -- ".ToPdf()" --> CV
    CV --> Core1
    CV --> Core4
    Core4 --> Core2
    Core4 --> Core3
    PD --> Core2
    PD --> Core3
```

---

## 2. Core 1: Pure C# OpenXML Excel Engine (`OpenXml/`, `Template/`, `Import/`, `Export/`)

An `.xlsx` file is a ZIP archive containing XML parts connected through `.rels` relationship files. SheetPdf never destroys untouched parts (logos, print settings, themes, custom metadata); unmodified archive entries are preserved byte-for-byte.

### Template Compilation & Rendering Flow

```mermaid
flowchart LR
    A["template.xlsx"] --> B["SheetTemplate.Compile()\nImmutable XlsxPackage Blueprint"]
    B --> C["Render(data)\nClone Blueprint in Memory"]
    C --> D["TableRowRepeater\nExpand {{Items.*}} Rows\nShift Merges, Formulas & Drawings"]
    D --> E["BindScalarCells\nNative Number/Date/Bool OR\nCross-Run RichTextReplacer"]
    E --> F["Fluent Overrides\n.SetCell() / .ReplaceText()"]
    F --> G["FlushChangesToPackage()\nClear Stale Formula <v>\nRemove calcChain.xml\nSet fullCalcOnLoad=1"]
    G --> H[".ToExcel() -> .xlsx"]
    G --> I[".ToPdf() -> Core 4 Bridge"]
```

### Key Engineering Invariants

1. **Zero Excel "Repair" Dialogs:**
   - OpenXML enforces strict XML child element ordering inside `<worksheet>` (`sheetData` -> `mergeCells` -> `pageMargins` -> `pageSetup` -> `headerFooter` -> `drawing`). `WorksheetMutator` and `TableRowRepeater` always insert or rewrite elements in schema order.
   - Modifying formula cells leaves `xl/calcChain.xml` pointing at stale coordinates. On flush, `WorksheetMutator` deletes `calcChain.xml` (along with its `[Content_Types].xml` and `workbook.xml.rels` references), clears stale cached `<v>` values on formula cells, and sets `<calcPr fullCalcOnLoad="1"/>` so Microsoft Excel recalculates every formula cleanly on open.
2. **Cross-Run Rich Text Preservation:**
   - Microsoft Excel frequently splits a single placeholder like `{{Customer.Name}}` across multiple `<r>` XML runs due to spellcheck or partial formatting (e.g., `{{Cust` + `omer.Name}}`).
   - `SharedStringTable` ignores East Asian `<rPh>` phonetic ruby tags while extracting logical text; `RichTextReplacer` slices character offsets across `<r>` boundaries and inherits the run properties (`<rPr>`) of the placeholder's opening character.
3. **Security Hardening (`XlsxPackage`):**
   - **Zip-Bomb protection:** Tracks cumulative decompressed bytes during ZIP extraction (default 128 MB limit) and aborts immediately if exceeded.
   - **XXE protection:** Every `XmlReader` uses `DtdProcessing.Prohibit` and `XmlResolver = null`.
4. **Enterprise Import & Code-First Export:**
   - `ExcelImporter` supports arbitrary `HeaderRow` / `DataStartRow` offsets, header signature verification against a reference template, leading-zero string preservation, and non-throwing cell-level error collection (`ImportResult<T>.Errors`).
   - `ExcelExporter` builds clean OpenXML workbooks directly from POCOs, records, or dictionaries using cached reflection metadata, East Asian/Vietnamese display-width auto-fit, freeze panes, and AutoFilters.

---

## 3. Core 2: Big-Endian TrueType & Glyph Subsetting Engine (`Pdf/Fonts/`)

Standard PDF Type 1 fonts (Helvetica/Times) only support WinAnsi single-byte encoding and cannot represent Vietnamese diacritics or CJK ideographs. SheetPdf parses `.ttf` and `.ttc` TrueType Collection binaries directly in pure C#.

### Binary Parsing & Subsetting Pipeline

```mermaid
flowchart LR
    F[".ttf / .ttc Bytes"] --> D["TrueTypeTableDirectory\nHandle 'ttcf' Collections\nReject CFF ('OTTO')"]
    D --> P["TrueTypeParser\nhead, hhea, maxp, hmtx\ncmap (Format 4 & 12), name, OS/2"]
    P --> PF["Immutable PdfFont\nThread-Safe Metrics & GID Lookup"]
    PF --> FR["FontRegistry\nPer-Rune Fallback Chain\n(Latin/VI -> CJK)"]
    FR --> S["TrueTypeSubsetter\nCollect Used GIDs + GID 0\nBFS Composite Component Closure"]
    S --> EMB["PdfFontEmbedder\n/Type0 + /CIDFontType2\n/W Widths + /ToUnicode CMap"]
```

### Critical Unicode Details

- **Unicode NFC Normalization:** macOS and certain input sources emit decomposed Vietnamese characters (`e` + combining circumflex + combining dot below), which fail to align properly in raw glyph streams. Every text measurement and drawing call normalizes to Unicode Form C (NFC) first.
- **Recursive Composite Glyph Closure (`TrueTypeSubsetter`):** In TrueType fonts, accented glyphs such as Vietnamese `ệ` are often stored as **composite glyphs** referencing component GIDs (`e` + `^` + `.`), sometimes nested multiple levels deep. If a subsetter drops a component glyph, Chrome may tolerate it while Adobe Acrobat Reader renders a blank box or reports a corrupt font. `TrueTypeSubsetter` parses every composite glyph's flag/argument stream in a BFS loop (with cycle protection) to retain every transitive component while zeroing unused glyphs in `loca`/`glyf` — typically shrinking multi-megabyte CJK collections down to tens of kilobytes.
- **Lossless Copy-Paste (`/ToUnicode` CMap):** Every embedded subset emits a complete `/ToUnicode` CMap mapping each 16-bit Glyph ID back to its UTF-16BE Unicode scalar value (including supplementary plane surrogate pairs), ensuring text copied from the PDF matches the original Vietnamese/Chinese string verbatim.

---

## 4. Core 3: ISO 32000 PDF Writer & Layout Engine (`Pdf/`, `Layout/`)

- **`PdfWriter`:** Serializes `%PDF-1.4` objects sequentially while recording exact byte offsets to emit a valid cross-reference table (`xref`) and `trailer`. Page content streams, embedded font subsets, and image pixel payloads are compressed with `ZLibStream` (`/FlateDecode`).
- **`PdfPageCanvas`:** Exposes a top-down coordinate system (`(0, 0)` at top-left, converted to ISO 32000 bottom-up `PageHeight - y`), tracks graphics state (`FillColor`, `StrokeColor`, `LineWidth`, `LineStyle`) to suppress redundant operators, and streams numbers/RGB/hex GIDs directly into its content buffer using `stackalloc` formatting (`PdfFormatting.AppendNumber` / `AppendHex4`) to avoid per-character string allocations.
- **`PdfImageDecoder`:** Pure C# decoders for:
  - **JPEG:** Extracts dimensions, color space, and passes raw compressed bytes straight through as `/DCTDecode` with zero re-encoding loss.
  - **PNG:** Parses `IHDR`/`PLTE`/`tRNS`/`IDAT`, decompresses and reverses all 5 PNG scanline filters (`None`, `Sub`, `Up`, `Average`, `Paeth`), and splits RGBA/indexed transparency into a separate `/SMask` alpha stream for clean transparent logos.
- **`PdfTextWrapper`:** Performs glyph-accurate line wrapping using real `hmtx` advance widths, supporting Latin word boundaries, natural CJK character breaks (with opening/closing punctuation rules), explicit `\n` newlines, and rune-safe hard-breaking for narrow cells.

---

## 5. Core 4: Unified Excel-to-PDF Bridge (`Bridge/`)

Converting a spreadsheet into a faithful print-ready PDF requires solving four distinct problems: **styles/colors**, **live formulas**, **grid geometry & pagination**, and **multi-layer drawing**.

```mermaid
flowchart TD
    WB["WorkbookStructure\n(Rendered or Standalone .xlsx)"] --> STY["1. Style & Color Resolution\nExcelThemeColors (RGB / Theme+Tint HSL / Indexed 64)\nExcelStyleSheet (cellStyleXfs inheritance)\nExcelValueFormatter (4-section numFmt + Dates)"]
    WB --> EVL["2. In-Memory Formula Eval\nExcelFormulaEvaluator\nMemoized AST + Cycle Guard\nSparse Range Iteration"]
    WB --> GEO["3. Worksheet Geometry\nExcelWorksheetModel\nMDW col width -> pt, row ht\nmergeCells, drawings (EMU -> pt)\nPageSetup, Print_Area, Print_Titles"]
    STY --> PLN["4. Layout & Pagination Plan\nAuto-expand wrapped row heights\nCompute FitToPagesWide scale\nVertical pagination protecting merges\nRepeat Print_Titles rows"]
    EVL --> PLN
    GEO --> PLN
    PLN --> DRW["5. 6-Layer Page Renderer\nL1: Background Fills\nL2: Optional Gridlines\nL3: Cell & Merge Perimeter Borders\nL4: Clipped/Overflow Text + Underline/Strike\nL5: Anchored Drawing Images\nL6: &L/&C/&R Headers & Footers"]
    DRW --> PDF["PdfDocument -> .pdf"]
```

### Notable Bridge Design Details

- **SpreadsheetML Theme Slot Swap:** In `xl/theme/theme1.xml`, `<a:clrScheme>` declares colors in order `dk1, lt1, dk2, lt2`, whereas SpreadsheetML `<color theme="N"/>` indices map `0 -> lt1`, `1 -> dk1`, `2 -> lt2`, `3 -> dk2`, `4..9 -> accent1..6`. `ExcelThemeColors` implements this exact swap plus the ISO/IEC 29500-1 HSL luminance `tint` formula.
- **In-Memory Formula Evaluator (`ExcelFormulaEvaluator`):** Because `SheetTemplate.Render()` clears stale cached `<v>` values for Excel safety, calling `.ToPdf()` directly on a rendered workbook evaluates formulas in memory before layout (`+ - * / ^ %`, comparisons, cross-sheet refs, and 16 core business functions including `SUM`, `COUNT`, `COUNTA`, `AVERAGE`, `MIN`, `MAX`, `PRODUCT`, `SUBTOTAL`, `ROUND`/`UP`/`DOWN`, `ABS`, `INT`, `MOD`, `IF`, `IFERROR`). Huge whole-column ranges such as `SUM(B1:B1048576)` iterate sparsely over populated cells only; unsupported functions gracefully fall back to cached `<v>`.
- **Messy Spreadsheet Guard:** Real accountant workbooks often contain hundreds of empty bordered rows below the actual table. `ExcelWorksheetModel.ComputeUsedBounds` trims excessive trailing empty styled rows/columns while keeping real content, intentional spacer rows, and anchored images intact.

---

## 6. Thread Safety, Determinism & Performance Architecture

| Component | Concurrency Model | Design Notes |
|---|---|---|
| `CompiledSheetTemplate` | **Immutable / Lock-Free** | `Render()` clones the internal `XlsxPackage` byte dictionary; safe to share as an ASP.NET Core singleton across unlimited concurrent requests. |
| `PdfFont` | **Immutable / Lock-Free** | Parsed TrueType tables are read-only; multiple concurrent PDF renders share one parsed font face safely. |
| `FontRegistry` | **Thread-Safe (`Lock`)** | Safe for concurrent resolution; `ExcelWorksheetPdfRenderer` wraps it in a per-render `RenderFontCache` so `ResolveChain` runs once per distinct Excel font style instead of once per cell. |
| `DataBinder` / `ExcelExporter` / `ExcelImporter` | **Thread-Safe (`ConcurrentDictionary`)** | Reflection metadata is cached once per CLR type. |
| **Determinism** | **Byte-Identical Output** | TrueType subset tags (`XXXXXX+`) are derived deterministically from SHA-256 of the sorted kept-GID set; identical inputs always produce identical PDF bytes. |
| **Locale Safety** | **Culture-Invariant Internals** | Roslyn analyzer rules `CA1304`/`CA1305` are enforced as build errors in `src/`, preventing comma-decimal corruption in XML or PDF streams on `vi-VN` / European servers. |
