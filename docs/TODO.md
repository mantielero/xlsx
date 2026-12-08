# Task breakdown

This file splits the large Phase 5 items from `AGENTS.md` into independently
committable tasks. A sub-task is only marked done when its unit/integration
tests pass in `nimble test`; Phase 5.1 itself stays unchecked until all four
sub-tasks are merged.

## Phase 5.1 — Full styles

- [x] **5.1a Style-sheet and theme document** — `src/xlsx/styles.nim`,
  `XlsxStylesDocument`: typed `cellXfs` / `cellStyleXfs` metadata, named styles,
  raw `dxfs`, indexed colors and theme color slots; edits use the span-based
  DOM so unmodified subtrees and unmodified package parts stay byte-identical.
  Tests: `tests/unit/tstyles.nim`.
- [x] **5.1b Typed differential and cell formats** — `numFmts`, `fonts`,
  `fills`, `borders`, `cellXfs` and `dxfs` parse into the existing `XlsxStyle` /
  `XlsxColor` types. Interning deduplicates records; add/update/clear keep ids
  stable by replacing records instead of shifting them. Tests in
  `tests/unit/tstylesformats.nim` round-trip all 164 `dxfs` of the
  conditional-formatting fixture and check raw subtrees and other parts.
- [x] **5.1c Rich strings** — `src/xlsx/richtext.nim` parses `<r><rPr>...<t>` runs
  from tokenizer events into the legacy `XlsxRiches` type. `XlsxStreamCell.riches`
  exposes runs for shared and inline strings in all three `sharedStrings` modes;
  `richTextCell` writes runs as `<is>` or `<si>` with the shared font serializer.
  Tests in `tests/unit/trichtext.nim` cover chunk boundaries, Strict prefixes,
  phonetic runs, both reader fixtures and writer round-trips.
- [x] **5.1d Writer integration and parity** — `XlsxWriteOptions.stylesDocument`
  lets `openStreamingWriter` reuse an open `XlsxStylesDocument`. `registerStyle`
  delegates to it, `close` writes its serialized styles and theme, and the
  package emits the theme relation and override. Tests in
  `tests/unit/twriterstyles.nim` check parity against openpyxl fixtures with
  named styles and 164 differential formats.

## Phase 5.2 — View and page

- [x] **5.2a Sheet views and panes** — typed `<sheetView>`, `<pane>` and
  `<selection>` metadata in the streaming reader, `writeSheetViews` and
  `freezePanes` in the writer, and schema-positioned emission through
  `sekSheetViews`. Unrecognised attributes and children remain preserved on
  the OPC and legacy paths. Tests in `tests/unit/tviews.nim` cover frozen and
  split panes, reader round-trip and XML parity with `openpyxl/sample.xlsx`.
- [x] **5.2b AutoFilter** — typed read/write of worksheet `<autoFilter>` and
  filtered columns, covering `filters`, `customFilters`, top10/dynamic/color/icon
  flags and x14 `<extLst>` presence. The writer emits the element in its
  schema position after `sheetData` and adds a hidden `_xlnm._FilterDatabase`
  defined name with an absolute A1 range. Tests in `tests/unit/tautofilter.nim`
  use a generated reference fragment because the corpus has no sheet-level
  autoFilter; plain-value and table-level filters are checked as negative
  guards.
- [x] **5.2c Hidden rows/columns and outline** — typed `collapsed`,
  `XlsxOutlinePr` and `XlsxSheetFormatPr` in the streaming reader; `setColumns`,
  `setOutlinePr`, `setSheetFormatPr` and `XlsxWriteRowOptions` in the writer;
  legacy `outlineLevel`/`collapsed` accessors that parse and write column
  attributes while preserving `<outlinePr>` in the DOM. Tests in
  `tests/unit/thiddenoutline.nim` cover three licensed fixtures, writer
  round-trip, backwards-compatible width/height calls, validation and a legacy
  edit/save/reload cycle.
- [x] **5.2d Page setup, margins, headers and footers** — typed `XlsxPrintOptions`,
  `XlsxPageMargins`, `XlsxPageSetup` and `XlsxHeaderFooter` in the streaming reader;
  `setPrintOptions`, `setPageMargins`, `setPageSetup` and `setHeaderFooter` in
  the writer, emitting their schema slots and escaping decoded header/footer
  codes once. `XlsxPageSetup` keeps a scoped `r:id` namespace when printer
  settings are referenced. Tests in `tests/unit/tpagesetup.nim` cover four
  licensed fixtures, typed round-trip, XML parity of margins/page setup and of
  header/footer text, validation of negative margins and control characters,
  and semantic preservation after a legacy cell edit.
- [x] **5.2e Print areas and titles** — typed `XlsxPrintArea` and
  `XlsxPrintTitles` views in the streaming reader, plus `setPrintArea`,
  `setPrintTitles` and `setDefinedNames` in the writer. Built-in print names
  share the workbook `<definedNames>` block with `_xlnm._FilterDatabase` and
  custom names, deduplicated by name and sheet scope. Tests in
  `tests/unit/tprintareas.nim` cover the licensed openpyxl fixture, a sheet
  name with apostrophe and ampersand, XML parity of generated defined names,
  coexistence with AutoFilter, validation and legacy preservation.

### Phase 5.3 — Rules

- [x] **5.3a Data validation** — typed `XlsxDataValidation`, `XlsxDataValidationType`,
  `XlsxDataValidationOperator` and `XlsxDataValidationErrorStyle` in the streaming
  reader; `setDataValidations` in the writer emits one schema-ordered
  `<dataValidations>` container with decoded formulas and escaped prompt/error
  text. Tests in `tests/unit/tdataValidations.nim` cover the licensed
  libxlsxwriter fixture, XML parity, all eight validation types and nine
  operators, extension passthrough, validation errors and legacy preservation.
  The tokenizer now gives decoded attribute values stable storage so several
  escaped attributes on one element can be read independently.
- [x] **5.3b Conditional formatting core** — typed `XlsxConditionalFormatting`,
  `XlsxCfRule`, `XlsxCfvo`, `XlsxCfColorScale`, `XlsxCfDataBar` and `XlsxCfIconSet` in the
  streaming reader; `setConditionalFormatting` in the writer emits core rules
  in schema order and escapes formulas and text once. `setWorksheetExtensions`
  copies an opaque worksheet `<extLst>` verbatim, including x14 rules, and a
  rule `extensionXml` does the same inside `<cfRule>`. Tests in
  `tests/unit/tconditionalFormatting.nim` cover the licensed openpyxl fixture,
  XML parity of core rules and both extension levels, escaped round-trips,
  custom cfvo types, validation errors and legacy preservation.
- [x] **5.3c Conditional formatting compatibility** — writable `containsText`,
  `top10`, `aboveAverage`, `duplicateValues` and `uniqueValues` rules. `top10`
  keeps `percent`, `bottom` and `rank`; `aboveAverage` keeps `aboveAverage`,
  `equalAverage` and `stdDev`. The XML parity test now round-trips all 30
  blocks from the licensed openpyxl fixture, including x14 extensions.
- [x] **5.3d Defined names and rules coexistence** — verified with
  `tests/unit/tdefinednames.nim`: custom, sheet-scoped `_xlnm._FilterDatabase`,
  `_xlnm.Print_Area` and `_xlnm.Print_Titles` names share one `<definedNames>`
  block, duplicate names are replaced in place, and validation and conditional
  formatting fragments remain intact on a legacy edit. Reference rewriting
  stays in Phase 7.

### Phase 5.4 — Tables

- [x] **5.4a Table reading and preservation** — typed `XlsxTable`,
  `XlsxTableColumn` and `XlsxTableStyleInfo` records in the streaming reader,
  resolved from worksheet table relationships. `tests/unit/ttables.nim` checks
  the licensed rust_xlsxwriter fixture, the `readSheetMetadata` option,
  malformed table parts and byte-identical preservation of the table part on a
  legacy edit.
- [x] **5.4b Streaming table writer** — `setTables` emits `tableN.xml` parts,
  one schema-ordered `<tableParts>` element, sheet relationships and content
  type overrides. It validates ids, names, references and columns, and escapes
  all caller text once. `tests/unit/ttables.nim` checks XML parity of the table
  part, `<tableParts>` fragment, relationship and content type against the
  licensed fixture, plus validation and reader round-trip of generated files.
- [x] **5.4c Structured references and coexistence** — verified with
  `tests/unit/ttables.nim`: a formula keeps `SUM(Sales[Amount])` unchanged, two
  tables get distinct parts and relationships, and `<autoFilter>`,
  `<conditionalFormatting>`, `<dataValidations>` and `<tableParts>` are emitted
  in ECMA-376 order alongside a deduplicated `_xlnm._FilterDatabase` name.
  Generated files round-trip through the streaming reader and a legacy edit
  copies both table parts byte for byte. Reference rewriting after
  insert/delete remains in Phase 7.

### Phase 5.5 — Comments

- [x] **5.5a Legacy note preservation baseline** — `tests/unit/tcomments.nim`
  verifies with the licensed `openpyxl/comments.xlsx` fixture that a legacy
  cell edit keeps every `commentsN.xml` and `vmlDrawingN.vml` part
  byte-identical and keeps both `<legacyDrawing>` fragments, relationships and
  content types semantically. `XlsxSheet.copy` drops drawing links by the
  contract pinned in 5.6f.
- [x] **5.5b Typed legacy note reader** — `XlsxComment` and `sheet.comments`
  expose authors, cell references, author ids, shape ids, part names and decoded
  run text from `.../comments` relationships. `tests/unit/tcomments.nim` checks
  both licensed comment parts, the `readSheetMetadata` option and malformed
  parts.
- [x] **5.5c Legacy note writer** — `setComments` emits `xl/comments1.xml`,
  a VML drawing, a schema-ordered `<legacyDrawing>` element, content types and
  worksheet relationships from one shared id allocator also used by tables.
  Raw `textXml` and `shapeXml` subtrees give XML parity with the licensed
  fixture; generated fallback text and shapes are escaped once. Tests cover
  parity, validation, reader round-trip and coexistence with tables.
- [x] **5.5d Threaded comments preserve only** — `tests/unit/tcomments.nim`
  synthesizes a threaded-comment part, a person part, their worksheet extension
  and OPC bookkeeping from the licensed fixture at test time. A legacy cell
  edit keeps both new parts byte-identical, keeps the `<extLst>` fragment and
  relationships semantically, and the reader still exposes only legacy notes.
  Threaded-comment creation is intentionally out of scope.

### Phase 5.6 — Images

- [x] **5.6a Image preservation baseline** — `tests/unit/timages.nim` pins
  `drawingN.xml`, drawing relationships, media and chart bytes across a legacy
  cell edit in the licensed `libxlsxwriter/image04.xlsx`,
  `calamine/empty_sheet.xlsx` and `openpyxl/sample.xlsx` fixtures. `<drawing>`,
  relationships and content types are compared semantically.
- [x] **5.6b License-clean anchor and header cases** — `tests/unit/timages.nim`
  synthesizes `oneCellAnchor`, `absoluteAnchor`, PNG/JPEG/GIF header bytes,
  drawing relationships and content types from the licensed BMP fixture. A
  legacy edit keeps every synthetic part byte-identical. No new binary fixture
  was committed because the corpus only has a BMP `twoCellAnchor` image.
- [x] **5.6c Typed image reader** — `XlsxImage`, `XlsxImageAnchor` and
  `sheet.images` expose anchor kinds, from/to cells, offsets, EMU extents,
  resolved media parts and content types plus raw anchor XML. Image bytes are
  opt-in via `readImageData` so metadata stays bounded by default.
  `tests/unit/timages.nim` checks licensed and synthetic anchors, the metadata
  option, empty and chart-only drawings, malformed parts and media bytes.
- [x] **5.6d Image dimension helpers** — `imageSize` reads PNG IHDR, JPEG SOF,
  GIF logical screen and BMP DIB dimensions without decoding image data.
  Unknown signatures return `xifUnknown` and zero dimensions; recognised but
  malformed headers raise `XlsxImageFormatError`. Tests in
  `tests/unit/timagedims.nim` cover synthetic headers, top-down BMP height,
  truncated/inconsistent fields and the licensed 32×32 BMP.
- [x] **5.6e Streaming image writer** — `setImages` writes `drawing1.xml`, its
  relationships, media parts, content types and a schema-ordered `<drawing>`
  element using the shared relationship allocator. Two-cell, one-cell and
  absolute anchors are supported; missing extents come from `imageSize` at 96
  DPI. `tests/unit/timages.nim` verifies XML parity with the licensed BMP
  fixture, synthetic anchor round-trips, coexistence with tables and notes,
  extent fallback and validation errors. It also pins unspecified reader
  anchor fields to -1 instead of zero.
- [x] **5.6f `XlsxSheet.copy` decision** — keep the documented drop behaviour.
  `XlsxSheet.copy` produces a worksheet without `<drawing>`, `<legacyDrawing>` or
  relationships, while the source keeps drawing, comment and media parts byte
  for byte. `tests/unit/timages.nim` pins this with the licensed image and
  comment fixtures; deep OPC cloning stays out of scope.
- [x] **5.6g Documentation closeout** — `docs/COMPAT.md` records read, write
  and preservation support for images, `tests/PARITY.md` lists the parity
  checks, and the phase is marked complete in `AGENTS.md`. Chart creation and
  deep drawing clones remain separate tasks.

### Phase 5.7 — Charts

- [x] **5.7a Chart preservation baseline** — `tests/unit/tcharts.nim` pins all
  six `chartN.xml` parts, drawing relationships and chart content types across
  a legacy cell edit in `openpyxl/sample.xlsx`. A synthetic `externalData`
  relationship and embedded workbook derived from that fixture are also kept
  byte for byte. Content types are compared only for chart parts because the
  legacy writer removes `calcChain` by design.
- [x] **5.7b Typed chart reader** — `sheet.charts` reports chart type, cached
  title, series with cached names and category/value references, anchor
  geometry, drawing/chart part names and raw anchor XML. `readChartData` opts
  into raw chart XML and `readSheetMetadata: false` skips chart parsing.
  `tests/unit/tcharts.nim` covers the six licensed line charts, both option
  values, chart-only drawings and malformed chart XML.
- [x] **5.7c Streaming line chart writer** — `setCharts` emits line charts with
  `graphicFrame` anchors, chart parts, shared drawing and worksheet
  relationships, and content types. `tests/unit/tcharts.nim` proves parity of
  drawing geometry and OPC metadata against the licensed six-chart fixture,
  checks typed round-trip metadata and pins input validation. Vendor
  `creationId` extensions are preserved on read but are not authored.
- [x] **5.7d Bar/column, pie and scatter charts** — `setCharts` now writes all
  four supported plot types with schema-ordered axes and series. Synthetic
  records derived from the licensed line-chart fixture round-trip through
  `sheet.charts`, input validation rejects unknown types, and a coexistence
  test checks unique relationships with images, tables and notes.
- [x] **5.7e Documentation closeout** — `docs/COMPAT.md` records chart read,
  write and preservation support with an executable example, `tests/PARITY.md`
  lists preservation, typed reading, line-chart and remaining-type parity, and
  `AGENTS.md` marks Phase 5.7 complete.

### Phase 5.8 — Preserve-only features

- [x] **5.8a External links baseline** — `tests/unit/tpreserve.nim` pins the
  licensed `calamine/errors.xlsx` external-link part, its external
  relationship and content type across a legacy cell edit. The parts already
  survive byte for byte; no library change was needed.
- [x] **5.8b Macro-enabled workbooks** — `tests/unit/tpreserve.nim` synthesizes
  a binary `vbaProject.bin` with its relationship and content types from a
  licensed fixture. The bytes survive a legacy edit; `save` now selects
  `macroEnabled.main+xml` for `.xlsm` paths while `.xlsx` and `.xltx` keep their
  existing MIME types.
- [x] **5.8c Pivot tables and caches** — `tests/unit/tpreserve.nim` synthesizes
  a full pivot table/cache/records chain from the licensed empty workbook and
  pins all five parts, four relationships and three content types across a
  legacy edit. No library change was needed.
- [x] **5.8d Slicers, controls and embedded objects** — `tests/unit/tpreserve.nim`
  synthesizes slicers with their cache chain, form-control properties, an
  ActiveX binary and an OLE embedding from the licensed empty workbook. All
  parts, their relationships (including the drawing relationship) and content
  types survive a legacy edit byte for byte. No library change was needed.
- [x] **5.8e Documentation closeout** — `docs/COMPAT.md` records macro-enabled
  and preserve-only support, `tests/PARITY.md` lists external-link, macro, pivot
  and slicer/control/OLE preservation, `docs/DECISIONS.md` and `changelog.md`
  capture the decisions and changes, and `AGENTS.md` marks Phase 5.8 complete.

### Phase 5.9 — Document properties

- [x] **5.9a Lossless property preservation** — `tests/unit/tdocprops.nim` pins
  byte-identical core/extended/custom parts after a legacy cell edit, and
  checks that changing one typed field keeps unknown fields and empty elements.
  Legacy `save` now reuses the original part bytes whenever properties are
  untouched and leaves untouched fields alone otherwise. Strict packages keep
  their parts verbatim through the OPC save path.
- [x] **5.9b Typed property reading** — `XlsxReader.properties` exposes core,
  extended and custom properties through `XlsxDocumentProperties`. Relationships
  are resolved with conventional-name fallback, local names work with Strict
  namespaces, and `readDocumentProperties: false` skips the small parts. Tests
  cover a Strict fixture, a synthetic custom-part fixture and a workbook with a
  dangling property relationship.
- [x] **5.9c Typed property writing** — `setProperties` emits core, extended and
  custom parts with escaped values, date `xsi:type`, OPC relationships and
  content types. `tests/unit/tdocprops.nim` checks XML parity against
  Excel-shaped reference parts, typed round-trip, the unchanged default output
  and validation of custom property names/kinds.
- [x] **5.9d Documentation closeout** — `docs/COMPAT.md` records full property
  read/write/preserve support, `tests/PARITY.md` lists preservation, typed read
  and typed write parity, and `docs/DECISIONS.md`, `changelog.md`, `AGENTS.md`
  and `docs/TODO.md` close the phase.

### Phase 5.10 — Sparklines

- [x] **5.10a Lossless sparkline preservation** — `tests/unit/tsparklines.nim`
  synthesises an Excel-shaped x14 sparkline extension and pins it byte for byte
  after a legacy cell edit. A conditional-formatting fixture verifies that
  nested rule-level `<extLst>` blocks are not mistaken for the worksheet one.
  Legacy `load` now snapshots the worksheet-level extension bytes and restores
  them after DOM serialisation.
- [x] **5.10b Typed sparkline reading** — `XlsxStreamSheet.sparklines` exposes
  `XlsxSparklineGroup` values parsed inside the existing worksheet extension pass.
  `XlsxSparklineKind`, `XlsxSparklineAxisKind`, `XlsxSparklineColorKind` and the item
  types cover type, axis modes, colours, formulas and destination references.
  Raw attribute text is kept for unrecognised values; `readSheetMetadata: false`
  skips the pass. Tests in `tests/unit/tsparklines.nim` cover three group types,
  all colour roles, custom axes, boolean options and the no-metadata option.
- [x] **5.10c Typed sparkline writing** — `setSparklines` serializes
  `XlsxSparklineGroup` values into the reserved x14 extension, escaping formulas
  and destination cells and omitting schema-default attributes. Raw
  `<extLst>` fragments supplied through `setWorksheetExtensions` are now held
  until close so typed sparklines can be merged without losing other x14
  extensions. Tests in `tests/unit/tsparklines.nim` cover XML parity, a typed
  round-trip, merging with the conditional-formatting fixture and validation.
- [x] **5.10d Documentation closeout** — `docs/COMPAT.md` records the full
  read/write/preserve matrix, `tests/PARITY.md` documents the synthetic
  Excel-shaped reference and its coverage, `AGENTS.md` marks Phase 5.10 done,
  and the rationale is kept in `docs/DECISIONS.md` and `changelog.md`.

### Phase 6.1 — Encrypted file reading

- [x] **6.1a Agile 4.4 decryption baseline** — `nimcrypto` added as a pure Nim
  dependency for AES-CBC/SHA/HMAC primitives; in-tree `src/xlsx/cfb.nim` reads
  the minimal CFB streams needed by MS-OFFCRYPTO. `src/xlsx/offcrypto.nim`
  decrypts Agile (4.4) password-encrypted OOXML packages. `openPackage`,
  `openReader` (`XlsxReaderOptions.password`) and legacy `load(password=...)`
  decrypt before ZIP parsing. `tests/unit/tencrypted.nim` generates an
  encrypted Agile package in-test, verifies stream and legacy reads, and checks
  wrong/missing password errors. No encrypted binary fixture committed.
- [x] **6.1b Non-Agile encryption diagnosed error** — `decryptEncryptedPackage`
  reports unsupported MS-OFFCRYPTO versions with a clear `XlsxCryptoFormatError`
  including the detected major.minor version and that only Agile (4.4) is
  supported. `tests/unit/tencrypted.nim` covers generated 2.2/3.2/4.2 CFB
  containers. Standard/CryptoAPI decryption remains unsupported.
- [x] **6.1c Limits and malformed-container hardening** — `src/xlsx/cfb.nim`
  enforces directory/FAT/stream size and chain bounds; `src/xlsx/offcrypto.nim`
  enforces a decrypted package size limit and fails with typed crypto errors.
  `tests/unit/tencrypted.nim` covers non-CFB input, missing required CFB streams
  and wrong/missing passwords. Dedicated fuzz targets remain future work.
- [x] **6.1d Documentation closeout** — `docs/COMPAT.md`, `tests/PARITY.md`,
  `docs/DECISIONS.md`, `changelog.md` and `AGENTS.md` record Agile 4.4 read
  support, clear diagnosed non-Agile errors, and hardening limits.

### Phase 6.2 — Sheet and workbook protection

- [x] **6.2a Legacy typed protection round-trip** — `XlsxSheetProtection` now
  reads/writes modern hash attributes (`algorithmName`, `hashValue`,
  `saltValue`, `spinCount`). Added `XlsxWorkbookProtection` with legacy and
  modern hash fields, load/save snapshot wiring in legacy workbook save, and
  public accessors. `tests/unit/tprotection.nim` covers sheet legacy password,
  sheet modern hash attrs, and workbook protection round-trip.
- [x] **6.2b Stream reader/writer protection support** — expose typed sheet and
  workbook protection in streaming reader/writer, including schema-ordered
  emission and preservation on edit.
- [x] **6.2c Protection hash helpers and verification** — legacy XOR hash and
  SHA-512 password verification/writing helpers as needed by the public API.
- [x] **6.2d Documentation closeout** — COMPAT, PARITY, DECISIONS, CHANGELOG and
  AGENTS record typed legacy and streaming sheet/workbook protection, modern hash
  attributes and the legacy XOR plus modern hash helpers. `AGENTS.md` marks
  Phase 6.2 complete.

### Phase 7.1 — Reference rewriting

- [x] **7.1a A1 reference engine** — `src/xlsx/formula/refs.nim` exposes
  `XlsxRefEdit` (axis/operation/position/count) and `rewriteFormula` /
  `rewriteReference`. It shifts cells, cell ranges, whole-row and whole-column
  ranges on insert/delete, preserves `$` markers, turns deleted targets into
  `#REF!`, and leaves string literals, structured references, function names,
  external workbook references and other-sheet references (unless the sheet is
  named) untouched. Tests in `tests/unit/trefs.nim`.
- [x] **7.1b Legacy formula rewriting on edit** — legacy
  `insertRow`/`deleteRow`/`insertCol`/`deleteCol` rewrite the formulas of every
  cell that belongs to the edited sheet before moving cells. Tests in
  `tests/unit/trefrewrite.nim`, including a save/load round-trip.
- [x] **7.1c Worksheet/workbook DOM ranges** — structural edits now rewrite
  data-validation `sqref` and formula ranges, conditional-formatting `sqref`
  and formula ranges, and workbook defined names scoped to the edited sheet.
  Shifts clamp at Excel's row/column limits. Hyperlink `ref` attributes are
  rebuilt from cells on save, so they need no rewrite. Tests in
  `tests/unit/trefdom.nim` use the licensed data-validation, conditional-
  formatting and hidden-sheets fixtures. Merged ranges move with cells; table
  parts and drawing anchors are covered by 7.1d and 7.1e.
- [x] **7.1d Table part references** — structural edits rewrite `<table ref>`,
  its `<autoFilter>` and `<sortState>` ranges in the `tableN.xml` parts reached
  through the sheet relationships. The parts stay byte-identical when nothing
  shifts. Tests in `tests/unit/trefdom.nim` use the licensed table fixture.
- [x] **7.1e Drawing anchors** — structural edits shift `from`/`to` anchor
  `<row>`/`<col>` coordinates in `drawingN.xml` parts; a coordinate inside a
  deleted range collapses to the deletion point and shifts clamp at Excel's
  limits. The parts stay byte-identical when nothing shifts. Tests in
  `tests/unit/trefdom.nim` use the licensed image fixture.
- [x] **7.1f Documentation closeout** — COMPAT, PARITY, DECISIONS, CHANGELOG and
  AGENTS record reference rewriting across cell formulas, worksheet DOM ranges,
  defined names, table parts and drawing anchors. `AGENTS.md` marks Phase 7.1
  complete.

### Phase 7.2 — Modern-function prefixes

- [x] **7.2a Prefix engine and table** — `src/xlsx/formula/future.nim` holds the
  `_xlfn.` future-function and dynamic-array tables plus the `_xlfn._xlws.`
  worksheet functions and `_xlpm.` LAMBDA parameters. `qualifyFormula` prefixes
  recognised calls, is idempotent, and skips string literals, quoted sheet names
  and structured references; `qualifyLambdaParameters` applies `_xlpm.` to named
  parameters. Tests in `tests/unit/tfuture.nim`.
- [x] **7.2b Writer integration** — the streaming writer qualifies cell formulas
  (option `XlsxWriteOptions.qualifyFutureFunctions`, default on), data-validation
  and conditional-formatting formulas; the legacy save path qualifies cell
  formulas. Tests in `tests/unit/tfuturewriter.nim`.

### Phase 7.3 — Array formulas and dynamic arrays

- [x] **7.3a CSE array-formula writing and legacy preservation** —
  `arrayFormulaCell`/`textArrayFormulaCell` write legacy CSE array formulas as
  `<f t="array" ref="...">`; `XlsxWriteCell.arrayFormula`/`arrayRef` carry the
  metadata and `arrayRef` is validated. The legacy path now parses `t="array"`
  and `ref` into `XlsxCell.formulaIsArray`/`formulaRef`, emits them on save in both
  save paths (fixing silent data loss on unrelated edits) and rewrites
  `formulaRef` on structural edits. Tests in `tests/unit/tarrayformula.nim`,
  including byte-for-byte parity against the licensed fixture.
- [x] **7.3b Dynamic arrays (`cm` + `metadata.xml`)** — `dynamicArrayCell`/
  `textDynamicArrayCell` write the formula as `t="array"` plus `cm="1"` and make
  the writer emit `xl/metadata.xml` (the `XLDAPR` metadata type and
  `xda:dynamicArrayProperties`), its content type and the workbook
  `sheetMetadata` relationship. The format was taken from real
  jmcnamara/XlsxWriter and rust_xlsxwriter output. Tests in
  `tests/unit/tdynamicarray.nim` compare the `xl/metadata.xml` body byte for
  byte against XlsxWriter's output and cover the attribute order (`r`, `s`,
  `cm`), the `_xlfn.` prefix on dynamic functions, the reader round-trip and the
  absence of the part when no dynamic formula is written.

### Phase 7.4 — Formula parser

- [x] **7.4a Tokenizer** — `src/xlsx/formula/parser.nim` `tokenizeFormula` splits
  formula text into typed tokens: numbers, string literals (with `""` escapes),
  booleans, error literals, A1 references (cells, ranges, whole columns/rows,
  `$` markers), sheet qualifiers, 3D spans, external workbooks, R1C1 references,
  structured table references, identifiers, operators, parentheses, commas,
  semicolons and braces. Whitespace is significant only as the range-intersection
  operator between two references. Tests in `tests/unit/tformulaparser.nim`.
- [x] **7.4b AST** — `parseFormula` builds a small expression tree with Excel
  operator precedence (comparison, `&`, `+`/`-`, `*`/`/`, `^`, and the space
  intersection operator), unary `-`/`+`/`@`, postfix `%`, function calls, nested
  parentheses and `{...}` array constants. Errors carry a source position.
  `tests/integration/tformulacorpus.nim` opens every fixture in
  `reference.json` with the streaming reader and parses every formula cell
  (25 fixtures, 113 formulas) with no error.

### Phase 7.5 — `fullCalcOnLoad` write option

- [x] **7.5a `fullCalcOnLoad` streaming option** — `XlsxWriteOptions.fullCalcOnLoad`
  (default on) emits `<calcPr calcId="124519" fullCalcOnLoad="1"/>` after the
  `definedNames` block. The fragment matches jmcnamara/XlsxWriter byte for byte.
  Tests in `tests/unit/tfullcalc.nim` cover the default, the opt-out and the
  schema position.

### Phase 7.6 — Evaluator package `xlsx_calc`

- [x] **7.6a Values and coercions** — `xlsx_calc/src/xlsx_calc/values.nim` defines
  `XlsxValue` (empty, number, string, boolean, error, array), the Excel error
  codes and Excel-style coercions (`toNumber`, `toText`, `toBool`, `compare`,
  `equals`) and operators (`+ - * / ^`, unary minus, `%`, `&`). Tests in
  `xlsx_calc/tests/tvalues.nim`.
- [x] **7.6b Evaluator** — `xlsx_calc/src/xlsx_calc/eval.nim` walks the
  `xlsx/formula/parser` AST through `evaluate`/`evaluateFormula`, resolving cells,
  ranges and names through `XlsxCalcContext`, with a core arithmetic/logic/text/
  math/statistics function set (array-aware `SUM`/`AVERAGE`/`MIN`/`MAX`/…).
  Tests in `xlsx_calc/tests/teval.nim`.
- [x] **7.6c Dependency graph** — `xlsx_calc/src/xlsx_calc/deps.nim` exposes
  `formulaReferences`, `DependencyGraph`, `addDependency`, `dependenciesOf` and
  `topologicalOrder` (with cycle detection). Tests in `xlsx_calc/tests/tdeps.nim`.
- [x] **7.6d Package** — `xlsx_calc/xlsx_calc.nimble` (`requires "xl"`), a
  `readme.md`, and a `nimble test` task. It is a separate package, out of the
  `xl` core.
