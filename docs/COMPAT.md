# Compatibility and feature matrix

Status: 2026-11-30, after Phases 0–5 and Phase 6.1a baseline. This document describes what the current
repository actually supports; items planned for Phases 5–7 are listed as gaps,
not as available functionality. The matrix follows the feature list in
`AGENTS.md` section 2 and the baseline findings in `docs/AUDIT.md`.

## API layers

| Layer | Module | Purpose |
| --- | --- | --- |
| Editor API (v2) | `xlsx/book/bookapi` | Create, open, edit and save a workbook with the ergonomic 1-based façade; untouched parts are preserved byte-for-byte. |
| Legacy DOM API | `xl/legacy` | The original v1 public API, removed in 2.0.0 (tag `v1-legacy-final`); migrate with `docs/MIGRATING.md`. |
| Streaming reader | `xlsx/reader` | Bounded-memory row iteration, three `sharedStrings` modes, dates, formulas and sheet metadata, including sheet views and panes. |
| Streaming writer | `xlsx/writer` | Constant-memory worksheets, format registry, schema-order elements, typed sheet views and panes, limits and shortest round-trip numbers. |
| Typed mapping | `xl/typemap` | `toSheet[T]` / `fromSheet[T]` for objects and tuples, `Option[T]`, `DateTime` and `Time`. |
| Autofit | `xlsx/util/autofit` | Embedded Calibri/Arial metrics, ECMA-376 column widths and line-break row heights. |
| OPC and XML core | `xlsx/opc`, `xlsx/zipio`, `xlsx/xmlio` | Raw parts, dirty tracking, ZIP64/deflate, pull tokenizer and small-part DOM. |
| Style document | `xlsx/styles` | Span-based access to `cellXfs`, named styles, `dxfs`, indexed colors and theme colors of an existing workbook; can be supplied to the streaming writer. |
| Rich strings | `xlsx/richtext` | Run-level `rPr` + `t` parsing into `XlsxRiches` and serialization for inline/shared strings. |
| CLI | `tools/xlsx_cli.nim` | `info`, `dump`, `to-csv`, `diff` and `validate`, also available as pure functions. |

There are three ways to handle a file:

1. **Legacy edit** — `xl.load` / `workbook.save`. Convenient for structured edits;
   parsed parts are rebuilt through the DOM, so byte-level preservation is only
   partial.
2. **OPC edit** — `openPackage` / `markDirty` / `save`. Undirty parts are copied
   without recompression, which is the lossless path for unknown features.
3. **New-file write** — `openStreamingWriter`. Intended for large outputs; it
   creates a new workbook rather than editing an existing one. Setting
   `XlsxWriteOptions.stylesDocument` reuses an existing workbook's style records
   and theme in that new package; the document must remain open until `close`.

In the matrix, **preserve** means "open a file, change an unrelated cell and
save it". `Yes (OPC)` means the OPC path keeps the part byte-for-byte even when
the legacy DOM path rewrites it.

## Feature matrix

Legend: **Yes** = typed API available; **Partial** = available with documented
limits or only as raw XML; **No** = no API; **N/A** = not a read/write feature.

| Feature | Read | Write | Preserve on edit | Notes |
| --- | --- | --- | --- | --- |
| ZIP central directory, ZIP64, stored/deflate, data descriptors | Yes | Yes | Yes | `xlsx/zipio.nim`, `xl/zipwriter.nim`; bounded reads and optional parallel block compression. |
| OPC parts, content types, relationships | Yes | Yes | Yes | `xlsx/opc.nim`; unknown parts stay raw, only dirty parts are serialized. |
| XML tokenizer / small-part DOM | Yes | Yes | Yes | Prefixes, Strict OOXML, BOM, CDATA, entities and chunk boundaries covered by tests. |
| Cell kinds `s`, `str`, `inlineStr`, `b`, `e`, `d`, `n`, empty cells and gaps | Yes | Yes | Yes | Streaming cells are `XlsxStreamCell`; writer cells are `XlsxWriteCell`. |
| Shared strings | Yes | Yes | Yes (OPC) | Eager, lazy offset and mmap read modes; writer appends `<si>` to a temporary file. |
| Rich strings | Yes | Yes | Partial (OPC) | `xlsx/richtext` exposes `XlsxRiches` on `XlsxStreamCell` for shared and inline strings; `richTextCell` writes runs with `<rPr>` fonts. Legacy keeps its limited `rPr` subset; OPC keeps the original part byte-for-byte. |
| Formulas: normal, shared, array, cached value | Yes | Yes | Partial (OPC) | Reader expands shared formulas and reports `formulaType`, `formulaRef`, `sharedIndex` and `cachedValue`. Writers emit plain formula text, legacy CSE array formulas via `arrayFormulaCell` (`t="array" ref="..."`), and qualify Excel 2010+ / dynamic-array function names with `_xlfn.`/`_xlfn._xlws.` (option `qualifyFutureFunctions`, default on; `qualifyLambdaParameters` handles `_xlpm.`). Legacy edits preserve `t="array"`/`ref` and rewrite the range on structural edits. `dynamicArrayCell` writes dynamic arrays (`cm="1"` plus an `xl/metadata.xml` part and `sheetMetadata` relationship), matching XlsxWriter/Excel. The writer emits `<calcPr calcId="124519" fullCalcOnLoad="1"/>` by default (option `fullCalcOnLoad`) so formulas recalculate on open. `xlsx/formula/parser` provides a tokenizer and AST for A1/R1C1/3D/structured references (read-only analysis; no evaluator). |
| Dates: built-in/custom formats, 1900 and 1904, ISO `t="d"` | Yes | Partial | Partial | `dateTimeValue` / `timeValue`; typed mapping serializes `DateTime` and `Time` as UTC serials. |
| Styles: fonts, fills, borders, alignment, protection, number formats | Yes | Yes | Partial | Legacy exposes the full `XlsxStyle`; the streaming registry deduplicates the same public type. |
| Style-sheet and theme metadata (`cellXfs`, `cellStyleXfs`, `dxfs`, named styles, indexed colors, theme slots) | Yes | Partial | Yes (OPC) | `xlsx/styles` reads these records as typed `XlsxStyle` values, interns formats, edits named styles, raw and typed `dxfs`, indexed and theme colors. Add/update/clear keep ids stable; unmodified subtrees and parts stay byte-identical. `stylesDocument` copies them, including the theme, into a new streaming workbook and appends equal styles only once. |
| Hyperlinks | Partial | Partial | Partial (OPC) | Legacy handles external links; internal `location` links are not modelled. Raw `<hyperlinks>` can be emitted with `writeSheetElement`. |
| Merged cells | Yes | Yes | Partial | Legacy `merge`/`unmerge`; streaming `mergedRangeAt`; writer accepts raw `sekMergeCells`. |
| Insert/delete rows and columns | N/A | Yes | Yes (rewritten) | Cell values and merges move. Cell formulas, data-validation and conditional-formatting `sqref`/formula ranges, defined names scoped to the edited sheet, table `ref`/`autoFilter`/`sortState` ranges and drawing `from`/`to` anchors are rewritten (`xlsx/formula/refs.nim`, `rewriteFormula`/`rewriteReference`); references to deleted cells become `#REF!` and anchor coordinates collapse to the deletion point. Unaffected parts stay byte-identical. |
| Freeze and split panes | Yes | Yes | Yes (OPC) | `XlsxSheetView`, `XlsxPane` and `XlsxSelection` expose typed read data; `writeSheetViews` and `freezePanes` emit schema-ordered fragments. OPC preserves unknown view attributes and children. |
| AutoFilter | Partial | Yes | Yes (OPC) | `XlsxAutoFilter` and `XlsxFilterColumn` expose range, value filters, custom filters and extension presence; `setAutoFilter` writes the fragment, its hidden `_xlnm._FilterDatabase` name and a verbatim x14 `<extLst>`. Legacy read remains raw XML. |
| Page setup, margins, headers and footers | Yes | Yes | Yes (OPC) | `XlsxPrintOptions`, `XlsxPageMargins`, `XlsxPageSetup` and `XlsxHeaderFooter` expose typed read data; the writer adds `setPrintOptions`, `setPageMargins`, `setPageSetup` and `setHeaderFooter`, including once-only escaping of header/footer codes and a scoped `r:id` for printer settings. Legacy preserves the fragments semantically on edit. |
| Data validation | Yes | Yes | Yes (OPC) | `XlsxDataValidation` exposes type, operator, prompts, errors, decoded formulas and extension presence; `setDataValidations` writes the schema-ordered container. Legacy preserves the raw fragment on edit; ranges are not adjusted on insert/delete (Phase 7). |
| Conditional formatting, including x14 extensions | Yes | Yes | Yes (OPC) | `XlsxConditionalFormatting` and `XlsxCfRule` expose core rules plus `containsText`, `top10`, `aboveAverage`, `duplicateValues` and `uniqueValues`. `setConditionalFormatting` writes all of them, keeping `percent`/`bottom`/`rank` and `aboveAverage`/`equalAverage`/`stdDev`; `extensionXml` and `setWorksheetExtensions` copy x14 fragments verbatim. Legacy preserves all fragments on edit; reference rewriting stays in Phase 7. |
| Tables and structured references | Yes (metadata) | Yes (tables) | Yes (OPC) | `sheet.tables` exposes typed table, column and style records; `setTables` writes matching table parts, relationships and content types. Structured-reference formulas are written verbatim and verified with two tables alongside AutoFilter, validation, conditional formatting and defined names. There is no dedicated structured-reference parser yet. Legacy edits copy table parts unchanged. |
| Images and drawing anchors | Yes | Yes | Yes (raw OPC) | `sheet.images` exposes anchor kinds, EMU geometry, resolved media parts and raw anchor XML; media bytes are opt-in via `readImageData`. `imageSize` decodes PNG, JPEG, GIF and BMP headers. `setImages` writes two-cell, one-cell and absolute pictures with media parts, drawing relationships, content types and XML parity against the licensed fixture. Drawing XML, relationships, media and chart parts survive a legacy cell edit byte for byte. `XlsxSheet.copy` deliberately drops drawings from the new sheet; the original keeps them byte for byte. |
| Charts | Yes (line, plus bar/column, pie and scatter metadata) | Yes (bar/column, line, pie and scatter) | Yes (raw OPC) | `sheet.charts` exposes chart type, cached title, series names and category/value references, anchor geometry, resolved chart parts and raw anchor XML; raw chart bytes are opt-in via `readChartData`. `setCharts` writes all four supported plot types with schema-ordered chart parts, shared drawing/worksheet relationships and content types. Chart XML, drawing relationships, embedded data and vendor extensions survive a legacy cell edit byte for byte. Unknown plot types remain readable as `xctUnknown` but are not authored. |
| Comments and threaded comments | Yes (legacy notes) | Yes (legacy notes) | Yes (raw OPC) | `sheet.comments` exposes authors, references and decoded note text; `setComments` writes matching comment and VML parts with `<legacyDrawing>`, relationships and content types. Raw text and shape subtrees keep XML parity; new notes get escaped text and default shapes. Threaded comments, person parts and `<extLst>` survive edits byte for byte or semantically, but have no creation API. `XlsxSheet.copy` deliberately drops `legacyDrawing` from the new sheet; the original keeps its notes byte for byte. |
| Defined names | Yes | Yes | Yes (OPC) | `reader.definedNames`, `definedNamesFor` and typed `printArea`/`printTitles` views; `setDefinedNames`, `setPrintArea`, `setPrintTitles` and AutoFilter share one deduplicated `<definedNames>` block that coexists with validation and conditional formatting. Names are not rewritten on sheet rename or insert/delete (Phase 7). |
| Macros (`.xlsm`, `vbaProject.bin`) | No (opaque) | No | Yes (raw OPC) | The VBA project stays opaque: its bytes, workbook relationship and content type survive a legacy cell edit byte for byte. Legacy `save` selects the macro-enabled workbook MIME for `.xlsm` paths and keeps the normal MIME for `.xlsx`/`.xltx`. No creation or editing API. |
| Document properties (`core.xml`, `app.xml`, `custom.xml`) | Yes | Yes | Yes (raw OPC) | `XlsxReader.properties` and `XlsxDocumentProperties` expose 13 core/extended fields plus typed custom properties (text, number, boolean, date); `setProperties` writes all of them with escaped values and OPC metadata. Legacy keeps 13 typed fields and now copies the original parts byte for byte when they are unchanged; unknown fields and empty elements survive edits. Strict namespaces and dangling property relationships are tolerated. |
| Sparklines (x14 extension) | Yes | Yes | Yes (restored bytes) | `sheet.sparklines` exposes groups, chart kinds, axis modes, all eight colour roles, source formulas and destination cells from the streaming pass. `setSparklines` writes escaped, schema-ordered groups into the reserved extension and merges with raw `<extLst>` content supplied by `setWorksheetExtensions`. Legacy cell edits restore the original worksheet-level `<extLst>` bytes; unknown types keep their raw attribute text. |
| Sheet and workbook protection | Yes | Yes | Partial | Legacy and streaming APIs read/write typed sheet and workbook protection, including modern hash attributes. Legacy XOR and modern SHA-512/SHA-384/SHA-256/SHA-1 hash helpers are provided; full UI/workflow protection semantics remain Excel-defined. |
| Hidden sheets, rows, columns, outline metadata | Yes | Yes | Yes (OPC) | Streaming reports visibility, `collapsed`, `XlsxOutlinePr` and `XlsxSheetFormatPr`; the writer offers `setColumns`, `setOutlinePr`, `setSheetFormatPr` and `XlsxWriteRowOptions`; legacy has typed row/column accessors and keeps `<outlinePr>` in the DOM. |
| Pivot tables, slicers, form controls, OLE objects, external links | No (opaque) | No | Yes (raw OPC) | Pivot tables/caches/records, slicers and their caches, form-control properties, ActiveX binaries, OLE embeddings and external links are opaque. All parts, workbook/worksheet/drawing relationships and content types survive a legacy cell edit byte for byte; tests use licensed fixtures plus synthetic OPC parts. No creation or editing API. |
| Typed object/tuple mapping | Yes | Yes | N/A | `toSheet` / `fromSheet`; `Option.none` becomes an empty cell. |
| Font-free autofit | Yes | Yes | N/A | Column widths before `sheetData`, row heights on each row. |
| CLI `info`, `dump`, `to-csv`, `diff`, `validate` | Yes | N/A | N/A | Pure functions plus an executable; exit codes 0/1/2. |

## Gaps explicitly out of scope for Phase 4

- High-level creation of panes, validation rules, conditional formatting rules,
  tables and the remaining chart customisations (Phase 5).
- Encryption: MS-OFFCRYPTO Agile (4.4) password-encrypted OOXML packages can be
  read via `openReader(..., XlsxReaderOptions(password: ...))`, `openPackage(...,
  password: ...)` and legacy `load(..., password: ...)` (Phase 6.1a).
  Non-Agile MS-OFFCRYPTO versions are rejected with a clear
  `XlsxCryptoFormatError` including the detected major.minor version (6.1b).
  CFB/decrypted-package size and chain limits are enforced (6.1c).
  Standard/CryptoAPI decryption and write/encryption remain pending.
- Nothing pending inside the core: reference rewriting, `_xlfn.` prefixes,
  dynamic arrays, the formula parser and `fullCalcOnLoad` are implemented
  (Phase 7). The formula evaluator lives in the separate `xlsx_calc` package
  (`xlsx_calc/values`, `xlsx_calc/eval`, `xlsx_calc/deps`); see `xlsx_calc/readme.md`.

## Executable examples

The snippets below are taken from `examples/compat.nim`, which is run by
`nimble example` on every CI job. You can also run it directly:

```bash
nim r examples/compat.nim
```

### Legacy DOM API

```nim
import xlsx

var workbook = newWorkbook()
var sheet = workbook.add("Hello")
sheet.cell("A1").value = "English:"
sheet["B1"].value = "Hello"
workbook.save(path)

var loaded = xl.load(path)
doAssert loaded.active["A1"].value == "English:"
```

### Streaming write and read

```nim
import xlsx

var writer = openStreamingWriter(path, "Data")
writer.writeRow(1, @[textCell("Name"), numberCell(42)])
writer.close()

var reader = openReader(path)
defer: reader.close()
for row in reader.sheet(0).rows:
  for cell in row.cells:
    echo cell.reference, " = ", cell.value
```

### Typed mapping with `Option` and `DateTime`

```nim
import std/[options, times]
import xlsx

xlType:
  type Person = object
    name {.xlColumn: "Full Name".}: string
    nickname: Option[string]
    born: DateTime

let born = dateTime(2020, mJan, 2, 3, 4, 5, zone = utc())
let people = @[Person(name: "Ada", nickname: none(string), born: born)]
var writer = openStreamingWriter(path)
writer.writeSheet(toSheet(people))
writer.close()

var reader = openReader(path)
defer: reader.close()
let loaded = fromSheet[Person](reader.sheet(0))
doAssert loaded[0].name == "Ada"
doAssert loaded[0].nickname.isNone
```

`xlType:` is required for the `{.xlColumn: "Name".}` pragma because Nim
2.0.16 and 2.2.14 reject user pragmas with arguments outside a macro. Tuples
cannot carry field pragmas; define an `xlColumnName` overload instead.

### Autofit

```nim
import xlsx

var writer = openStreamingWriter(path)
writer.writeSheet(data, 1, XlsxAutoFitOptions(enabled: true))
writer.close()
```

`writer.setColumnWidths(widths)` and `writer.writeRow(row, cells, height)` are
the lower-level primitives. Direct writer users must call them before and while
writing rows respectively.

### Charts

```nim
import xlsx

var series = XlsxChartSeries(name: "Revenue", nameRef: "Sheet1!$B$1",
  categoryRef: "Sheet1!$A$2:$A$4", valueRef: "Sheet1!$B$2:$B$4")
var chart = XlsxChart(chartType: xctLine, title: "Revenue by quarter",
  series: @[series], anchor: XlsxImageAnchor(kind: xiakTwoCell,
    fromCol: 0, fromRow: 0, fromColOffset: 0, fromRowOffset: 0,
    toCol: 8, toRow: 16, toColOffset: 0, toRowOffset: 0))
var writer = openStreamingWriter(path, "Sheet1")
writer.setCharts(@[chart])
writer.close()

let reader = openReader(path)
defer: reader.close()
doAssert reader.sheet(0).charts[0].chartType == xctLine
```

`XlsxChartType` also covers `xctBar`, `xctPie` and `xctScatter`. Raw chart XML is
available with `openReader(path, XlsxReaderOptions(readChartData: true))`.

### CLI

```bash
nim c -r --path:. tools/xlsx_cli.nim -- info workbook.xlsx
nim c -r --path:. tools/xlsx_cli.nim -- to-csv workbook.xlsx --sheet 1
nim c -r --path:. tools/xlsx_cli.nim -- diff left.xlsx right.xlsx
nim c -r --path:. tools/xlsx_cli.nim -- validate workbook.xlsx
```

The same commands are available without subprocesses through `infoText`,
`dumpText`, `csvText`, `diffText`, `validateText` and `runCli`.
