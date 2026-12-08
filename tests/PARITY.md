# Writer XML parity (Phase 3, task 3.6)

`tests/integration/tparity.nim` compares parts written by the constant-memory
writer with the corresponding parts of real `.xlsx` fixtures whose
`docProps/app.xml` declares `Microsoft Excel` or `Microsoft Macintosh Excel`.
The comparison uses the Phase 0 harness in `tools/xmlcmp.nim`, which ignores
attribute order, namespace declarations, prefixes, comments and formatting
whitespace. All fixtures are already tracked in `fixtures/manifest.tsv` and
licensed in `fixtures/LICENSES.md`; no new binary is added by this task.

## Projection rules

Excel writes optional parts that the writer does not create yet (themes, calc
chains, custom sheet views, revision metadata). Comparing whole documents would
therefore fail for reasons unrelated to the writer. Each test projects both
documents onto the elements and attributes the writer owns:

- **Worksheet**: only the selected root children (`dimension`, `sheetData` and,
  where relevant, `tableParts`, `mergeCells`, `dataValidations` or
  `conditionalFormatting`) are kept. Page elements are compared separately in
  `tests/unit/tpagesetup.nim`: Strict `pageMargins`/`pageSetup` fragments are
  compared directly, and calamine header/footer text is compared after decoding.
- **Rows**: only `r` is kept. Excel's `spans` and revision attributes are
  outside the writer surface. `hidden`, heights, outline levels and `collapsed`
  are covered by the typed `XlsxWriteRowOptions` path in
  `tests/unit/thiddenoutline.nim`, but `tparity.nim` projects them out because
  it compares the original raw-fragment path.
- **Cells**: `r`, `t` and, in the style test, `s` are kept. A `t="s"` cell is
  resolved through the corresponding `sharedStrings.xml`, so different string
  insertion orders do not matter. Empty cells that the reader skips are dropped
  from the expected side as well.
- **Numbers**: `<v>` text and numeric `val` attributes are canonicalised with
  `formatNumber(parseFloat(...))`, the same round-trip formatter used by the
  writer. This removes differences such as `78.459999999999994` vs `78.46`
  without weakening the comparison of the numeric value.
- **Formulas**: formula text is compared; `t` and `ref` attributes of `<f>` are
  intentionally projected out (array/shared formula metadata belongs to
  Phase 7.3).
- **Styles**: the selected `<font>` children are filtered to the attributes the
  writer supports, sorted by local name, and the selected `<xf>` is compared
  without `fontId` because Excel keeps two unused fonts before the red one.
- **Package**: content types are projected to the parts the writer emits;
  relationship `Id` values are ignored; only `sheets` is kept from
  `workbook.xml`; core properties are compared structurally because the author
  string is intentionally `xl` in generated files. Defined names are compared
  separately in `tests/unit/tprintareas.nim`, where generated print names,
  AutoFilter names and custom names share one `<definedNames>` block;
  `tests/unit/tdefinednames.nim` adds validation and conditional formatting to
  that mix and checks the block after a legacy edit. Data
  validation parity uses `libxlsxwriter/data_validation01.xlsx` in
  `tests/unit/tdataValidations.nim`; generated validation types that the corpus
  does not cover are checked there as round-trips. Conditional formatting
  parity uses `openpyxl/conditional_formatting.xlsx` in
  `tests/unit/tconditionalFormatting.nim`, comparing all 30 rule fragments and
  both rule-level and worksheet-level `<extLst>` fragments.

## Coverage matrix

| Feature | Excel fixture | Compared part(s) | Projection |
| --- | --- | --- | --- |
| Boolean cells | `libxlsxwriter/types02.xlsx` | `sheet1.xml` | dimension, rows, `t="b"`, `<v>` |
| Error cells and cached formulas | `calamine/errors.xlsx` | `sheet1.xml` | dimension, cells, `<f>` text, `<v>` |
| Numeric formula cells | `rust_xlsxwriter/array_formula01.xlsx` | `sheet1.xml` | dimension, cells, `<f>` text |
| Shared strings | `rust_xlsxwriter/table01.xlsx` | `sheet1.xml`, `sharedStrings.xml` | resolved `<si>` values and list order |
| `tableParts` | `rust_xlsxwriter/table01.xlsx` | `sheet1.xml` | raw fragment and schema position |
| Table metadata | `rust_xlsxwriter/table01.xlsx` | `xl/tables/table1.xml`, worksheet relationships, content types | typed id, names, reference, columns and style; written part and `<tableParts>` compared to the fixture; source bytes preserved on legacy edit |
| Multiple tables and rules | generated in `tests/unit/ttables.nim` | `sheet1.xml`, `xl/tables/table1.xml`, `xl/tables/table2.xml`, worksheet relationships, content types | two `rId` entries, ECMA-376 order of AutoFilter, conditional formatting, validation and `tableParts`; structured-reference formula preserved |
| Numbers and shared strings at scale | `calamine/strict_iso_paths.xlsx` | `sheet1.xml` | 76 rows × 18 columns, canonical numbers |
| Styled string cell and `cellXfs` | `apache_poi/SampleSS.strict.xlsx` | `sheet1.xml`, `styles.xml` | red font, selected `xf`, `s` reference |
| `dataValidations` | `libxlsxwriter/data_validation01.xlsx` | `sheet1.xml` | raw fragment and schema position |
| `mergeCells` | `openpyxl/sample.xlsx` | `sheet1.xml` | all 17 merge ranges |
| `conditionalFormatting` | `openpyxl/conditional_formatting.xlsx` | `sheet1.xml` | all 30 core and compatibility rules, x14 `<extLst>` fragments |
| Content types and relationships | `libxlsxwriter/types02.xlsx` | `[Content_Types].xml`, `.rels`, `workbook.xml`, `workbook.xml.rels`, `core.xml` | writer-owned entries only |
| Legacy notes and VML | `openpyxl/comments.xlsx` | `comments1.xml`, `comments2.xml`, `vmlDrawing1.vml`, `vmlDrawing2.vml`, `legacyDrawing`, worksheet relationships, content types | typed author/reference/text; comment and VML bytes unchanged after edit; writer XML parity for comments, VML, `legacyDrawing`, relationships and content types |
| Threaded comments | synthetic parts based on `openpyxl/comments.xlsx` | `threadedComment1.xml`, `person1.xml`, worksheet `<extLst>`, worksheet relationships, content types | new parts byte-identical after edit; extension and OPC metadata preserved semantically; no creation API |
| Bitmap image | `libxlsxwriter/image04.xlsx` | `drawing1.xml`, drawing relationships, `image1.bmp`, `<drawing>`, content types | drawing, relationship and media bytes unchanged after edit; `<drawing>` and OPC metadata preserved semantically |
| Empty drawing | `calamine/empty_sheet.xlsx` | `drawing1.xml`, `<drawing>`, worksheet relationships, content types | empty `wsDr` part unchanged after edit; XML fragment and OPC metadata preserved semantically |
| Chart drawing | `openpyxl/sample.xlsx` | `drawing1.xml`, drawing relationships, `chart1..6.xml`, `<drawing>`, content types | drawing, relationships and chart bytes unchanged after edit; XML fragment and OPC metadata preserved semantically |
| Synthetic anchors and headers | synthetic parts based on `libxlsxwriter/image04.xlsx` | `drawing1.xml`, drawing relationships, BMP/PNG/JPEG/GIF media, content types | `twoCellAnchor`, `oneCellAnchor` and `absoluteAnchor` parts and media bytes unchanged after edit; OPC metadata preserved semantically |
| Typed image geometry | `libxlsxwriter/image04.xlsx` and synthetic anchors | `drawing1.xml`, drawing relationships, media parts | `XlsxImage` geometry, anchor kind, media part/content type and raw XML match the source anchors; media bytes match when `readImageData` is enabled |
| Image header dimensions | synthetic PNG/JPEG/GIF headers and licensed `image1.bmp` | media bytes | `imageSize` reports 2×3 for synthetic headers, 32×32 for the licensed BMP and top-down BMP height as positive; malformed or unknown bytes follow the documented contract |
| Streaming image writer | `libxlsxwriter/image04.xlsx` and synthetic anchors | `drawing1.xml`, drawing relationships, `image1.bmp`, `<drawing>`, content types | generated drawing and worksheet fragment match the fixture semantically; all anchor kinds round-trip, extents can be derived from headers and relationship ids coexist with tables and notes |
| Sheet copy drawing contract | `libxlsxwriter/image04.xlsx` and `openpyxl/comments.xlsx` | `drawing1.xml`, drawing relationships, `image1.bmp`, `comments1.xml`, `vmlDrawing1.vml`, worksheet `<drawing>`/`<legacyDrawing>` | copied sheet has no drawing element or relationships; source drawing, note and media parts stay byte-identical and both files still load |
| Chart preservation | `openpyxl/sample.xlsx` plus synthetic external data | six `chartN.xml`, drawing relationships, chart relationships, `xl/embeddings/workbook1.xlsx`, chart content types | all parts byte-identical after a legacy cell edit; drawing fragment and relationship set preserved; `calcChain` removal by the legacy writer is expected |
| Typed chart reading | `openpyxl/sample.xlsx` | `drawing1.xml` and six `chartN.xml` | `sheet.charts` reports six line charts with cached titles, series references, indices, names, IDs and anchor geometry; `readChartData` returns the exact chart part bytes and `readSheetMetadata: false` skips chart metadata |
| Streaming line chart writer | `openpyxl/sample.xlsx` | drawing geometry and relationships, six chart parts, worksheet `<drawing>`, content types | generated drawing geometry and relationship set match the fixture semantically (vendor `creationId` extensions are not authored), all parts load back with the same titles, series and anchors, and invalid input is rejected |
| Remaining chart types | synthetic records derived from `openpyxl/sample.xlsx` | four `chartN.xml` parts, shared drawing with an image, table and note | bar/column, line, pie and scatter parts contain the expected plot element and round-trip their type, title and series; a mixed drawing yields four unique worksheet relationships and readable image, chart, table and note metadata |
| External links | `calamine/errors.xlsx` | `externalLink1.xml`, external relationship, workbook relationship, content type | link part and external target survive a legacy cell edit byte for byte; workbook relationship and content type are preserved |
| Macro project | synthetic `vbaProject.bin` from `calamine/empty_sheet.xlsx` | binary part, workbook relationship, content types | binary bytes (including NUL) survive a legacy edit; `.xlsm` output uses the macro-enabled workbook MIME while `.xlsx` keeps the normal MIME |
| Pivot chain | synthetic pivot parts from `calamine/empty_sheet.xlsx` | pivot table, cache definition, cache records, four relationships, three content types | all five parts are byte-identical after a legacy edit; workbook, worksheet, table and cache relationships remain resolvable |
| Slicers, controls and OLE | synthetic parts from `calamine/empty_sheet.xlsx` | slicer/cache, control properties, ActiveX binary, OLE embedding, drawing/worksheet/workbook relationships | all parts and the drawing relationship file are byte-identical after a legacy edit; every relationship target still resolves |
| Document property preservation | `openpyxl/sample.xlsx`, `calamine/date_1904.xlsx`, `apache_poi/SampleSS.strict.xlsx` | `core.xml`, `app.xml`, `custom.xml` | legacy cell edit leaves all property parts byte-identical; changing one field keeps unknown fields and empty elements; Strict parts are copied verbatim by the OPC layer |
| Typed property reading | licensed transitional, Strict and custom-property fixtures | `core.xml`, `app.xml`, `custom.xml` | core/extended fields and custom values match the source parts, including Strict namespaces and all four supported `vt` kinds; dangling relationships and the disable option are handled |
| Typed property writing | Excel-shaped reference parts based on licensed fixtures | `core.xml`, `app.xml`, `custom.xml`, package relationships and content types | generated parts match reference XML semantically, round-trip through `XlsxReader.properties`, and the default output remains the fixed minimal property set |
| Sparkline preservation | Excel-shaped x14 extension synthesized into `calamine/empty_sheet.xlsx` | worksheet `<extLst>` | a legacy cell edit leaves the sparkline extension byte-identical; nested rule-level `<extLst>` blocks in `openpyxl/conditional_formatting.xlsx` are not mistaken for the worksheet extension |
| Typed sparkline reading/writing | Excel-shaped extension synthesized from licensed fixtures | worksheet `<extLst>` | typed groups, axis modes, eight colour roles, formulas and destination cells round-trip; generated extension has XML parity with the reference fragment and merges with the x14 conditional-formatting `<ext>` without changing its bytes |

The sparkline rows use an Excel-shaped synthetic extension because the licensed
corpus has no sparkline fixture; its uri, namespaces and element structure match
Excel's x14 sparkline extension.

Raw worksheet fragments (`mergeCells`, `tableParts`) are written verbatim by
`writeSheetElement`; typed setters additionally emit `dataValidations` and core
`conditionalFormatting`. The parity tests assert that the fixture's elements
are emitted unchanged and placed correctly relative to `sheetData`.

## Encrypted OOXML (Phase 6.1)

Phase 6.1 covers MS-OFFCRYPTO Agile (4.4) reading, not XML emission parity.
`tests/unit/tencrypted.nim` generates an Agile-encrypted CFB in-test, decrypts
it through `openReader` and legacy `load`, and checks wrong/missing passwords
and diagnosed non-Agile version errors. No encrypted binary fixture is
committed.

## Formula parser (Phase 7.4)

`tests/unit/tformulaparser.nim` exercises the tokenizer and AST: numbers,
strings, booleans, errors, A1 cells/ranges/columns/rows with `$` markers, sheet
qualifiers with quotes, 3D spans, external workbooks, R1C1 references,
structured table references, identifiers, operator precedence and
associativity, unary/percent, function calls, array constants, the space
intersection operator and positioned errors. `tests/integration/tformulacorpus.nim`
opens every fixture in `reference.json` with the streaming reader and parses
every formula cell (25 fixtures, 113 formulas), failing on any parse error.

## `fullCalcOnLoad` (Phase 7.5)

`tests/unit/tfullcalc.nim` checks that the streaming writer emits
`<calcPr calcId="124519" fullCalcOnLoad="1"/>` by default (the exact fragment
jmcnamara/XlsxWriter produces for a default workbook), that
`XlsxWriteOptions.fullCalcOnLoad: false` omits it, and that it follows the
`definedNames` block in schema order.

## Dynamic arrays (Phase 7.3b)

`tests/unit/tdynamicarray.nim` checks `dynamicArrayCell`: the cell carries
`cm="1"` after `r`/`s` with `<f t="array" ref="...">`, the writer emits
`xl/metadata.xml`, its content type and the workbook `sheetMetadata`
relationship. The `xl/metadata.xml` body is compared byte for byte with real
jmcnamara/XlsxWriter output for the same `dynamic_array01` case; the
reader round-trip and the `_xlfn.UNIQUE` prefix are also pinned. The expected
format was read from jmcnamara/XlsxWriter `metadata.py`/`worksheet.py` and
rust_xlsxwriter `src/metadata.rs` plus their `dynamic_array0*.xlsx` fixtures.

## Array formulas (Phase 7.3a)

`tests/unit/tarrayformula.nim` checks writing legacy CSE array formulas
(`<f t="array" ref="A1:A3">`): the emitted fragment matches the licensed
`rust_xlsxwriter/array_formula01.xlsx` fixture byte for byte, the cell
round-trips through the streaming reader (`sftArray`, `formulaRef`), text array
formulas keep `t="str"`, malformed `arrayRef` is rejected, and the legacy path
preserves `t="array"`/`ref` on an unrelated edit while rewriting the range on a
structural edit.

## Modern-function prefixes (Phase 7.2)

`tests/unit/tfuture.nim` checks the `_xlfn.`/`_xlfn._xlws.`/`_xlpm.` tables and
the `qualifyFormula`/`qualifyLambdaParameters` scanners (idempotency, string and
structured-reference exclusions). `tests/unit/tfuturewriter.nim` checks that the
streaming writer (default and opt-out) and the legacy save path emit the prefixes
for cell formulas, and that data-validation/conditional-formatting formulas are
qualified.

## A1 reference rewriting (Phase 7.1)

`tests/unit/trefs.nim` covers the `rewriteFormula`/`rewriteReference` engine:
cell, cell-range, whole-row and whole-column shifts, absolute markers, split and
collapsed ranges, `#REF!` for deleted targets, string/structured/function/
external/other-sheet exclusions, edit validation and clamping at Excel's
row/column limits. `tests/unit/trefrewrite.nim` checks that legacy insert/delete
rewrite the formulas of the edited sheet and that the result survives a
save/load round-trip. `tests/unit/trefdom.nim` checks that data-validation and
conditional-formatting `sqref`/formula ranges, sheet-scoped defined names, table
`ref`/`autoFilter` ranges and drawing `from`/`to` anchors are rewritten in the
licensed fixtures, and that untouched table/drawing parts stay byte-identical.

## Sheet and workbook protection (Phase 6.2)

`tests/unit/tprotection.nim` pins legacy sheet/workbook protection round-trip,
modern hash attributes, streaming reader/writer typed protection round-trip,
legacy XOR hash vectors, and SHA-512 modern hash generation/verification. Files
are generated in-test; no binary fixture is committed.

## Result of the comparison

The content-type test found a real mismatch: the writer used
`application/vnd.openxmlformats-package.extended-properties+xml` for
`docProps/app.xml`, while Excel, the legacy writer and ECMA-376 use
`application/vnd.openxmlformats-officedocument.extended-properties+xml`. The
writer constant was corrected and `tests/unit/tstreamingwriter.nim` now pins the
standard value.

Known non-goals of this task: themes, rich-text runs, shared/array formula
metadata, drawings, charts, macros and author metadata. They are either
preserved by the legacy save path or scheduled for Phase 5/7.
