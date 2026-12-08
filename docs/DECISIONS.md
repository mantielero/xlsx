# Decisions

All decisions are dated, name the discarded alternative and give the reason.
This file is the authoritative record for choices that are not obvious from
the code.

## 2026-11-30 — Phase 6.1 encrypted file reading dependency

- **Decision:** use `nimcrypto` (pure Nim, MIT) as a normal dependency for
  MS-OFFCRYPTO decryption primitives (AES-CBC, SHA-1/256, HMAC, PBKDF2). The
  CFB/OLE container reader is implemented in pure Nim inside `xl` because the
  required subset is small (read two streams from an encrypted OOXML package).
- **Discarded alternative:** make crypto optional behind `-d:xlCrypto` with a
  runtime "not compiled with encryption support" error, or depend on a C
  library/OpenSSL. The flag adds build complexity and a confusing failure mode
  for a small pure-Nim dependency; C bindings conflict with the core no-C
  rule.
- **Reason:** nimcrypto is pure Nim, already commonly used in the ecosystem, and
  covers the MS-OFFCRYPTO Agile primitives needed by 6.1. A small in-tree CFB
  reader avoids another dependency and keeps limits/validation in one place.

## 2026-11-30 — CI: macOS compat on demand

- **Decision:** macOS compatibility smoke tests (`nimble testCompat`, Nim 2.0.16
  and 2.2.14) no longer run on every push/PR. They run only via
  `workflow_dispatch` when input `run_macos` is true. Linux full tests,
  sanitizers and Windows compat smoke remain on push/PR.
- **Discarded alternative:** keep macOS on every PR with reruns, or remove macOS
  coverage entirely. Reruns were consuming time and blocking merges; removing
  coverage entirely would lose a platform signal.
- **Reason:** macOS runners showed repeated queue/cancellation instability and
  high cost relative to the project's OS-independent core. On-demand runs keep
  the signal available before releases or when touching platform-sensitive code.

## 2026-11-30 — CI: Linux full, macOS/Windows OS-compat smoke

- **Decision:** normal CI runs the full `nimble test` + `nimble example` on
  Linux with Nim 2.0.16 and 2.2.14, and an AddressSanitizer/UndefinedBehaviorSanitizer
  job on Linux. macOS and Windows run `nimble testCompat` on Nim 2.0.16 and
  2.2.14: a smoke suite covering file I/O, ZIP/OPC, streaming read/write,
  round-trip, CLI, parallel read and contract tests. `actions/cache` caches
  `~/.nimble` keyed by OS, Nim version and `xlsx.nimble` hash.
- **Discarded alternative:** keep the full 3-OS × 2-Nim matrix for every test,
  or split tests into many parallel macOS jobs. The full matrix was slow and
  expensive, especially on macOS where queued/cancelled runners stalled merges.
  Splitting into many macOS jobs multiplies runner cost and recompiles common
  modules.
- **Reason:** `xl` is mostly OS-independent; Linux provides full coverage while
  macOS/Windows still exercise platform-sensitive paths (file I/O, path
  handling, ZIP/streaming, CLI). This is a deliberate deviation from the
  original AGENTS 0.6 full-matrix wording; AGENTS 0.6 and this entry record the
  current policy. If platform-specific regressions appear, the compat suite
  should be expanded or a targeted full run added.

## 2026-11-29 — Phase 5.10 closeout

- **Decision:** Phase 5.10 is considered done with lossless byte preservation,
  typed streaming reads and typed writes of x14 sparkline groups. The licensed
  corpus has no sparkline fixture, so `tests/unit/tsparklines.nim` synthesizes an
  Excel-shaped extension from `calamine/empty_sheet.xlsx` and documents it in
  `tests/PARITY.md`.
- **Discarded alternative:** add an unlicensed Excel-generated sparkline file to
  the corpus, or leave Phase 5.10 open until one is available. The first would
  violate the fixture licence rule; the second would block a feature whose uri
  and element structure are already pinned by the existing reference XML.
- **Reason:** the executable test pins the exact namespace, uri, child names and
  typed values, while the licensed conditional-formatting fixture supplies a
  real x14 extension to prove that merging does not corrupt unknown content.

## 2026-11-29 — Phase 5.10c typed sparkline writing

- **Decision:** `setSparklines` serializes only non-default group attributes and
  defers both typed and raw worksheet `<extLst>` fragments until `close`, where
  the sparkline extension is merged into the raw list. An earlier sparkline
  extension with the reserved uri is replaced; every other `<ext>` is copied
  verbatim.
- **Discarded alternative:** write the typed extension immediately through a
  second `sekExtLst` element, or rebuild the whole extension list from a DOM.
  Duplicate `<extLst>` elements violate the worksheet schema, and a DOM would
  reorder attributes and whitespace in extensions the writer does not own.
- **Reason:** the merge keeps the final schema slot unique and preserves opaque
  x14 conditional formatting supplied by `setWorksheetExtensions`. Emitting
  only non-default attributes lets generated XML match a real Excel-shaped
  extension fragment under the parity harness.

## 2026-11-29 — Phase 5.10b typed sparkline reading

- **Decision:** parse `x14:sparklineGroups` inside the existing bounded
  `loadSheetMetadata` token pass and expose `XlsxSparklineGroup` values on
  `XlsxStreamSheet.sparklines`. Enum fields carry the semantic value, while
  `kindText`, `minAxisText` and `maxAxisText` keep raw attribute strings.
- **Discarded alternative:** parse the worksheet with the span-based DOM used
  for small parts, or add a second full pass dedicated to extensions. Both
  allocate a document model or duplicate I/O for a feature that already appears
  inside the metadata token stream.
- **Reason:** the reader stays bounded and keeps one pass per worksheet. Raw
  strings prevent silent loss when Excel or another generator emits an
  unrecognised sparkline type or axis mode.

## 2026-11-29 — Phase 5.10a lossless sparkline preservation

- **Decision:** legacy `load` snapshots the raw bytes of the worksheet-level
  `<extLst>` element using a lightweight element-depth scan, and `$` restores
  those bytes after the worksheet DOM is serialised. Nested `<extLst>` blocks
  inside conditional formatting rules are explicitly skipped.
- **Discarded alternative:** let the XML DOM re-serialise the extension, or add
  a typed sparkline model to the legacy editor. The DOM reorders attributes and
  normalises empty tags, changing user bytes on every unrelated cell edit.
- **Reason:** x14 sparklines and future worksheet extensions are opaque to the
  legacy path. Restoring the original span keeps the lossless default without
  parsing or expanding those extensions.

## 2026-11-29 — Phase 5.9 closeout

- **Decision:** close Phase 5.9 with lossless preservation, typed reading and
  typed writing of core, extended and custom document properties. The shared
  `XlsxDocumentProperties` type and the tests in `tests/unit/tdocprops.nim` are
  the executable contract; `docs/COMPAT.md` and
  `tests/PARITY.md` describe the fidelity.
- **Discarded alternative:** keep properties as an opaque legacy-only feature
  or add a separate property model for the streaming writer.
- **Reason:** property parts are small, appear in nearly every workbook and
  were already partially typed in legacy code, so one shared model closes the
  read/write gap while the raw-byte snapshot keeps edits lossless.

## 2026-11-29 — Phase 5.9c typed property writing

- **Decision:** `XlsxStreamingWriter.setProperties` accepts the same
  `XlsxDocumentProperties` object returned by the reader. Fields are emitted in
  the ECMA-376 order used by the licensed Excel fixtures; `created`/`modified`
  carry `xsi:type="dcterms:W3CDTF"`. Custom properties use the Excel format id,
  sequential `pid` values starting at 2, and `vt` tags matching the typed kind.
- **Discarded alternative:** reuse the legacy `XlsxProperties` serializer or
  always emit a fixed property set as the writer did before.
- **Reason:** the reader/writer share one type, so a property round-trip needs
  no conversion. The fixed minimal parts remain the default for callers that
  never call `setProperties`, keeping the existing output contract intact.

## 2026-11-29 — Phase 5.9b typed property reading

- **Decision:** `XlsxReader.properties` is an `XlsxDocumentProperties` object with
  the 13 legacy fields plus typed custom properties. Property parts are located
  by relationship kind with a conventional-name fallback, and parsed with the
  span DOM by local name so Strict namespaces need no separate code path.
  Reading is enabled by default and can be disabled with
  `XlsxReaderOptions.readDocumentProperties`.
- **Discarded alternative:** reuse the legacy `XlsxProperties` type and its
  XML-tree parser, or read every package part eagerly into memory.
- **Reason:** the legacy type has no custom properties and depends on the old
  DOM; the span DOM keeps this pass bounded. Local-name matching already proved
  robust for other small parts, and a dangling relationship must not fail a
  read.

## 2026-11-29 — Phase 5.9a lossless document properties

- **Decision:** legacy `load` snapshots the typed properties and the raw
  `core.xml`/`app.xml` bytes. `save` copies the original bytes when the typed
  values are unchanged; when a field changes, only that field is rewritten and
  all other elements (including empty ones and unknown fields such as
  `dc:language`, `cp:revision` or `TitlesOfParts`) are left intact.
- **Discarded alternative:** continue serialising both parts from the 13-field
  typed view on every save, or add typed fields for every known property.
- **Reason:** the previous behaviour dropped empty known elements and changed
  the XML declaration and namespace order on every edit, violating the
  lossless default. Snapshotting the raw parts gives byte-for-byte fidelity
  for untouched properties without expanding the typed API.

## 2026-11-29 — Phase 5.8 closeout

- **Decision:** close Phase 5.8 as preserve-only. External links, macros, pivot
  chains, slicers, controls and OLE objects are opaque parts whose bytes,
  relationships and content types survive a legacy edit. `docs/COMPAT.md` and
  `tests/PARITY.md` describe the supported fidelity, and `tests/unit/tpreserve.nim`
  is the executable contract.
- **Discarded alternative:** expose typed readers/writers for these parts or
  introduce a dedicated fixture for each one.
- **Reason:** preservation is already guaranteed by the OPC layer, and adding
  typed APIs here would suggest write support that this phase explicitly does
  not provide. Licensed fixtures plus synthetic OPC parts give repeatable
  coverage without redistributing files with unclear licences.

## 2026-11-29 — Phase 5.8d slicer, control and OLE preservation

- **Decision:** synthesize a slicer plus cache chain, form-control properties,
  an ActiveX binary and an OLE embedding from the licensed empty workbook, and
  pin all parts and relationships in `tests/unit/tpreserve.nim`. No library
  change was needed.
- **Discarded alternative:** download a workbook with real controls or OLE
  objects, or expose typed APIs for these parts in this phase.
- **Reason:** these features are preserve-only by design. The synthetic parts
  exercise the same OPC paths as real files without adding a fixture or an API
  that would imply write support.

## 2026-11-29 — Phase 5.8c pivot preservation

- **Decision:** synthesize a pivot table, cache definition, cache records and
  their relationship chain from the licensed `calamine/empty_sheet.xlsx` fixture
  and pin them in `tests/unit/tpreserve.nim`. No library change was needed.
- **Discarded alternative:** download a pivot workbook or add a typed pivot
  reader in this phase.
- **Reason:** the legacy editor already copies opaque parts and relationships
  byte for byte, so a synthetic chain proves preservation without a new fixture
  or new API surface.

## 2026-11-29 — Phase 5.8b macro-enabled MIME type

- **Decision:** legacy `save` maps `.xlsm` paths to
  `application/vnd.ms-excel.sheet.macroEnabled.main+xml`; `.xlsx` and `.xltx`
  keep their previous MIME types. The VBA project remains opaque: its bytes,
  relationship and content type are copied unchanged.
- **Discarded alternative:** change the workbook MIME whenever a
  `vbaProject.bin` part is present, regardless of the output extension.
- **Reason:** the macro MIME describes the output package. Saving a
  macro-enabled workbook to `.xlsx` is a valid conversion that must not claim to
  be macro-enabled, and keying on the extension matches Excel's behaviour while
  preserving the existing `.xlsx`/`.xltx` contract.

## 2026-11-29 — Phase 5.8a external links baseline

- **Decision:** pin the licensed `calamine/errors.xlsx` external-link part, its
  external relationship and its content type in `tests/unit/tpreserve.nim`.
  No library change was needed because opaque parts and relationships already
  survive a legacy edit byte for byte.
- **Discarded alternative:** add a typed external-link API in Phase 5.8.
- **Reason:** the phase is explicitly preserve-only. Typed access belongs with
  the formula and link work in Phase 7, and adding it here would risk changing
  parts that must remain byte-identical.

## 2026-11-29 — Phase 5.7 closeout

- **Decision:** close Phase 5.7 with preservation, typed reading and writing of
  bar/column, line, pie and scatter charts, documented with an executable
  example in `examples/compat.nim`.
- **Discarded alternative:** leave chart creation as a later phase or add a
  second generic XML dependency for chart parts. Preservation and the span DOM
  already covered the required fidelity without new dependencies.
- **Reason:** the licensed corpus, parity harness and streaming writer already
  provide the tests and structure needed; the documented API is verified by
  `nimble example` on every CI job.

## 2026-11-29 — Phase 5.7d remaining chart types

- **Decision:** reuse one `XlsxChart` record for bar/column, line, pie and scatter
  charts, emitting schema-ordered plot elements and axes per kind. Pie charts
  omit category/value axes. `setCharts` and `setImages` now share the worksheet
  `<drawing>` element regardless of call order.
- **Discarded alternative:** separate writer types per chart kind and a second
  drawing part for charts. Both would duplicate the relationship and element
  bookkeeping already covered by the image writer and would complicate mixed
  drawings.
- **Reason:** the licensed fixture has only line charts, so deriving synthetic
  records from it validates all four serializers without adding unlicensed
  fixtures. The mixed-drawing test proves that relationship ids remain unique.

## 2026-11-29 — Phase 5.7c line chart writer

- **Decision:** `setCharts` writes schema-ordered `c:chartSpace` line charts and
  shares one `drawing1.xml` with `setImages`. The worksheet `<drawing>` element
  and relationship are allocated only once, whichever setter is called first.
  Vendor `a:extLst/creationId` elements are treated as opaque source data: they
  are preserved by the legacy editor and exposed through `rawXml`, but a new
  workbook does not invent them. Drawing relationship order is semantic-free,
  so parity tests compare the relationship set rather than element order.
- **Discarded alternative:** one drawing part per chart or retaining the raw
  fixture chart XML verbatim. Per-chart drawings would add relationships and
  content types not present in the reference file; copying unknown XML would
  carry fixture-specific sheet names and cache values into new workbooks.
- **Reason:** one shared drawing matches the licensed reference and the
  existing image writer, keeps relationship ids stable, and avoids fabricating
  vendor metadata while still preserving it on edit.

## 2026-11-29 — Phase 5.7b typed chart reader

- **Decision:** always parse small `chartN.xml` parts for metadata when sheet
  metadata is enabled, and expose raw chart XML only through
  `XlsxReaderOptions.readChartData`. Drawing parts are parsed once into both
  `sheet.images` and `sheet.charts`; unsupported plot types are reported as
  `xctUnknown` while their raw XML remains available. Anchor extents are read
  from the picture's `spPr/xfrm/ext` or the graphic frame's `xfrm/ext`, never
  from unrelated `a:ext` elements in extension lists.
- **Discarded alternative:** always load and retain every chart part as a
  string, or use a generic DOM for the Excel-critical drawing part. Both would
  raise memory use for chart-heavy workbooks; the span DOM already preserves
  unknown content without a new dependency.
- **Reason:** chart metadata stays bounded and consistent with the existing
  image reader options, while callers that need full chart XML can opt in.
  Restricting extent lookup avoids confusing OOXML extension elements with
  drawing geometry.

## 2026-11-29 — Phase 5.7a chart preservation baseline

- **Decision:** keep chart preservation in a dedicated `tests/unit/tcharts.nim`
  and compare chart XML, drawing relationships and chart content types after a
  legacy cell edit. Synthesise one chart `externalData` relationship and an
  embedded workbook at test time from the licensed six-chart fixture.
- **Discarded alternative:** compare the whole `[Content_Types].xml` byte for
  byte or add a new binary fixture with embedded workbook data. The legacy
  writer deliberately removes `calcChain`, so the whole file cannot match, and
  the licensed corpus already covers six charts without a new download.
- **Reason:** preservation is the first requirement for charts. The test keeps
  image tests focused, covers chart-specific OPC bookkeeping that the fixture
  lacks, and records that `calcChain` removal is expected rather than data loss.

## 2026-11-29 — Phase 5.6 closeout

- **Decision:** mark Phase 5.6 complete with image preservation, typed reading,
  strict header dimensions, streaming image writing and a pinned
  `XlsxSheet.copy` contract. No new dependencies or binary fixtures were added.
- **Discarded alternative:** claim general drawing or chart creation from the
  image writer. `setImages` only emits pictures with the three tested anchor
  kinds; chart XML stays opaque and chart creation belongs to Phase 5.7.
- **Reason:** every sub-task has a round-trip or XML parity test, local
  `nimble test`, `nimble example`, Nim 2.0.16 and ASan/UBSan runs are green, and
  the remaining limits are documented instead of hidden.

## 2026-11-29 — Phase 5.6f `XlsxSheet.copy` drawing contract

- **Decision:** keep the documented behaviour: `XlsxSheet.copy` removes
  `<drawing>` and `<legacyDrawing>` from the copied worksheet and gives it no
  worksheet relationships. The source sheet keeps its drawing, comment and
  media parts byte for byte. `tests/unit/timages.nim` pins this contract for
  the licensed image and comment fixtures.
- **Discarded alternative:** deep-clone drawings, drawing relationships, media,
  VML and comment parts with unique names and rewritten relationship ids and
  content types. A simpler alternative was to share the source drawing part
  between both worksheets.
- **Reason:** cloning needs OPC bookkeeping for parts that may contain charts,
  threaded comments or unknown extensions, and sharing one part across sheets
  risks cross-sheet edits and Excel repair prompts. Copy currently creates a
  worksheet part with no relationships, so dropping drawing links keeps the
  saved package self-consistent. Callers can add pictures or notes to the new
  sheet with `setImages` or `setComments`; a future copy API can opt into a
  full clone once part-name allocation is available.

## 2026-11-29 — Phase 5.6e streaming image writer

- **Decision:** `setImages` reuses the reader's `XlsxImage` records and writes one
  `xl/drawings/drawing1.xml`, one drawing relationship part, sequential
  `xl/media/imageN.ext` parts, unique content-type defaults, a drawing override
  and a schema-ordered worksheet `<drawing>`. Relationship ids come from the
  same `relCount` allocator used by tables and comments. Extents are taken from
  typed anchors or derived with `imageSize` at 96 DPI; cell anchors without
  explicit EMU offsets use default Excel column and row sizes.
- **Discarded alternative:** copy each reader's `rawXml` subtree verbatim and
  rewrite embedded `r:embed` ids. That would preserve unknown drawing
  extensions, but it couples new parts to source relationship ids and cannot
  construct pictures from scratch. A generic chart/drawing writer was also
  rejected as too broad for this task.
- **Reason:** typed generation gives exact XML parity with the licensed
  `libxlsxwriter/image04.xlsx` fixture and keeps the writer constant-memory.
  Tests cover all three anchor kinds, header-derived extents, MIME extension
  mapping, unique content types and coexistence with `setTables` and
  `setComments`. The reader now explicitly initialises absent anchor fields to
  -1 so a missing position cannot be mistaken for origin `(0, 0)`.

## 2026-11-29 — Phase 5.6d image dimension helpers

- **Decision:** add a byte-only `imageSize` helper that reads PNG IHDR, JPEG SOF,
  GIF logical screen and BMP DIB headers. It returns `xifUnknown` with zero
  dimensions for unrecognised signatures and raises `XlsxImageFormatError` for
  recognised but truncated or inconsistent headers. BMP uses byte 14 as the DIB
  start and validates that the DIB fits before the pixel-data offset from byte 10.
- **Discarded alternative:** decode pixels with a generic image library or infer
  sizes from worksheet anchor extents. Both add dependencies or wrong answers:
  an anchor extent is a display size, not the source image resolution, and the
  core must stay dependency-free.
- **Reason:** the writer needs pixel dimensions to emit default EMU extents, and
  readers need them without loading the whole image decoder stack. Strict
  bounds prevent hostile media parts from causing out-of-bounds reads. Tests use
  synthetic headers for PNG/JPEG/GIF, the licensed 32×32 BMP, top-down BMP height
  and several malformed cases.

## 2026-11-29 — Phase 5.6c typed image reader

- **Decision:** parse small `drawingN.xml` parts with the span DOM into
  `XlsxImage` and `XlsxImageAnchor` records. `a:blip r:embed` is resolved through
  the drawing's relationships to the OPC media part and content type. Geometry
  is reported in EMU, two-cell pictures also expose the `<a:ext>` from their
  shape, and the full anchor subtree stays available as `rawXml` for unknown
  extensions. `readSheetMetadata: false` skips the pass.
- **Discarded alternative:** always copy media bytes into each image. Large
  embedded photos would defeat bounded-memory reads, so `XlsxReaderOptions.readImageData`
  defaults to false and callers opt in only when bytes are needed. Another
  alternative was to thread drawing coordinates through the row tokenizer, but
  drawings are small separate parts and are already handled by the span DOM.
- **Reason:** the licensed BMP fixture supplies a real `twoCellAnchor`, while
  the synthetic fixture covers `oneCellAnchor`, `absoluteAnchor` and PNG/JPEG/GIF
  targets. Tests also verify that empty drawings and chart-only `graphicFrame`
  anchors do not create false images and that malformed drawings raise
  `XlsxXmlFormatError`.

## 2026-11-29 — Phase 5.6b synthetic anchor and header cases

- **Decision:** extend the licensed BMP fixture at test time with a synthetic
  drawing containing `twoCellAnchor`, `oneCellAnchor` and `absoluteAnchor`, plus
  PNG/JPEG/GIF media headers, drawing relationships and content-type defaults.
  `tests/unit/timages.nim` verifies that a legacy edit keeps all of them
  byte-identical.
- **Discarded alternative:** commit a new binary fixture with PNG/JPEG/GIF
  images. No redistributable fixture in the corpus has those anchor kinds or
  headers, and a synthesized ZIP stays license-clean and deterministic. Content
  types and relationships are compared through OPC metadata, not raw bytes,
  because `.rels` is not an OPC part.
- **Reason:** this closes the corpus coverage gap before implementing header
  parsing and a writer. Synthetic bytes are only used to prove opaque
  preservation here; real dimension decoding gets its own strict unit tests in
  5.6d.

## 2026-11-29 — Phase 5.6a image preservation baseline

- **Decision:** pin preservation before adding typed image APIs.
  `tests/unit/timages.nim` edits a cell in three licensed fixtures and checks
  drawing XML, drawing relationships, BMP media, chart parts and content types
  after a legacy save. `<drawing>` is compared as XML; opaque parts are compared
  byte for byte.
- **Discarded alternative:** add a new binary PNG/JPEG image fixture. The corpus
  already has a FreeBSD-licensed BMP image, an MIT-licensed empty drawing and an
  MIT-licensed chart drawing that covers `xdr:graphicFrame`; extra anchor kinds
  and headers will be synthesized at test time in 5.6b.
- **Reason:** drawing and media parts are currently preserved only because the
  OPC layer treats them as opaque. This test makes that contract explicit
  before any writer starts emitting `drawingN.xml` and media parts.

## 2026-11-29 — Phase 5.5d threaded comment preservation

- **Decision:** keep threaded comments preserve-only. `tests/unit/tcomments.nim`
  synthesizes a `threadedComment1.xml`, a `person1.xml`, an `<extLst>` with
  `<x14:comments>`, content-type overrides and worksheet relationships from the
  licensed legacy fixture at test time. A legacy cell edit is asserted to keep
  both new parts byte-identical and the extension and relationships semantically
  intact. The typed reader continues to expose only legacy notes.
- **Discarded alternative:** add typed creation or editing for threaded
  comments. That needs the full x14/person schema, comment ids and UI state and
  belongs after preservation is proven; inventing a minimal writer would risk
  producing files Excel repairs. Committing a binary threaded-comment fixture
  was also rejected because no suitable redistributable fixture is available.
- **Reason:** synthetic parts keep the corpus license-clean while covering the
  exact unknown-part paths used by legacy saves. The tests verify the promised
  preserve-only contract without expanding the public API.

## 2026-11-29 — Phase 5.5c legacy note writer

- **Decision:** `setComments` writes one `xl/comments1.xml`, one
  `xl/drawings/vmlDrawing1.vml`, a schema-ordered `<legacyDrawing>` element,
  worksheet relationships and content types. Callers use `XlsxComment` records;
  raw `textXml` and `shapeXml` subtrees are copied verbatim when they came from
  a reader, so XML parity with the licensed fixture is exact for rich text and
  VML anchors. New comments use once-escaped text and a default note shape.
  Tables and comments allocate relationship ids from one shared `relCount`.
- **Discarded alternative:** write only cell text and generate every VML shape
  from scratch. That would lose rich-text runs and the original anchors when a
  note is copied between files, and would break XML parity. A second
  worksheet relationship counter for comments would also collide with the
  table ids already emitted on close.
- **Reason:** the small span DOM can expose raw subtrees cheaply, preserving
  user formatting without a general VML writer. The shared allocator keeps
  coexistence with `setTables` deterministic. Validation rejects malformed
  references, inconsistent authors, invalid raw fragments and repeated calls,
  while the generated file round-trips through the typed reader.

## 2026-11-29 — Phase 5.5b typed legacy note reader

- **Decision:** resolve `.../comments` worksheet relationships beside tables and
  parse each small `commentsN.xml` with the span-based DOM into `XlsxComment`
  records. The reader concatenates decoded text from `<text>` descendants,
  resolves `authorId` through `<authors>`, validates A1 references and records
  the source part. `readSheetMetadata: false` skips this pass.
- **Discarded alternative:** reuse the streaming tokenizer over `commentsN.xml`.
  These parts are small, need nested run text and author lookup, and are already
  handled by the span-based DOM used for workbook metadata; a second parser
  would duplicate code. Rich formatting is intentionally not exposed yet: the
  text is decoded once and `XlsxRiches` is reserved for cells.
- **Reason:** `openpyxl/comments.xlsx` supplies two comment parts with two
  authors and both single-run and multi-run notes under the documented MIT
  licence, so typed reading and malformed-input tests need no new fixture or
  dependency.

## 2026-11-29 — Phase 5.5a legacy note preservation baseline

- **Decision:** pin preservation with tests only before adding a typed comment
  API. `tests/unit/tcomments.nim` edits two sheets of the licensed
  `openpyxl/comments.xlsx` fixture and compares comment and VML parts as raw
  bytes, `<legacyDrawing>` fragments as XML, and relationships and content
  types through OPC metadata.
- **Discarded alternative:** compare the whole `.rels` and `[Content_Types].xml`
  files byte for byte. The legacy writer normalises relationship targets and
  attribute order, so that would fail without indicating lost user data. A
  second alternative was to add a new binary fixture, but `comments.xlsx`
  already contains two comment parts, two VML drawings and two authors under
  the documented MIT licence.
- **Reason:** this establishes the preservation contract before any new writer
  touches these parts. `XlsxSheet.copy` remains a known limitation because it
  deliberately drops drawing links; changing it needs its own relationship
  bookkeeping and is not part of a cell-edit round-trip.

## 2026-11-29 — Phase 5.4c table coexistence verification

- **Decision:** verify multi-table output through the public API only. The test
  writes two typed tables, a structured-reference formula, AutoFilter, data
  validation, conditional formatting and a custom defined name, then checks
  element order, relationships, content types, reader round-trip and legacy
  preservation. `XlsxTable` and `setTables` already validate names, ids and
  columns, and `setDefinedNames` already deduplicates `_xlnm._FilterDatabase`;
  no production change was needed.
- **Discarded alternative:** add a structured-reference parser or rewrite table
  formulas when multiple tables are present. That belongs to the formula work in
  Phase 7 and would change behaviour without a failing case here: formula text
  is already written and read verbatim. A second alternative was to add a new
  multi-table binary fixture, but the generated file is deterministic and the
  existing licensed `table01.xlsx` already pins the single-table XML shape.
- **Reason:** this task closes Phase 5.4 by proving that table parts share the
  worksheet schema slot and OPC bookkeeping with the other rules added in
  Phases 5.2 and 5.3. Reference rewriting after insert/delete stays explicitly
  outside this phase, and no new fixture or dependency is required.

## 2026-11-29 — Phase 5.4b streaming table writer

- **Decision:** add `setTables` to the streaming writer. It emits one
  `<tableParts count="N">` element in the ECMA-376 slot, writes `tableN.xml`
  parts, a worksheet `_rels` part with `../tables/tableN.xml` targets and one
  content type override per table. The writer reuses the reader's `XlsxTable`
  records, ignores their source `partName` and assigns sequential part names.
  Table ids, names, references and columns are validated; all caller text is
  escaped once. `totalsRowShown` and all four `tableStyleInfo` booleans are
  written explicitly because Excel does so and the fixture requires it.
- **Discarded alternative:** let callers supply raw `<tableParts>` XML through
  `writeSheetElement` and build the OPC parts themselves. That would repeat
  relationship and content-type bookkeeping and make XML parity with the
  licensed fixture manual. A second alternative was to omit attributes equal
  to schema defaults, which would break parity with Excel's generated part.
- **Reason:** tables are small parts, so serializing them into bounded strings
  on close preserves constant memory. The licensed `table01.xlsx` fixture
  already defines the exact table part and relationship shape, so no new
  fixture or dependency is needed.

## 2026-11-29 — Phase 5.4a table reading and preservation

- **Decision:** resolve worksheet table relationships during metadata loading
  and parse each related `tableN.xml` with the existing span-based DOM into
  `XlsxTable`, `XlsxTableColumn` and `XlsxTableStyleInfo` records. The reader keeps
  raw A1 references for the table and its nested autoFilter, validates them and
  records the part name, so a caller can find the source part. Table metadata
  is skipped when `readSheetMetadata` is false. No table parts are rewritten by
  this task: legacy saves keep their bytes, relationships and content types.
- **Discarded alternative:** parse table parts with the streaming tokenizer
  used for worksheets. Table parts are small and already have a span-based DOM
  that gives decoded attributes and raw subtrees; adding a second parser here
  would duplicate logic without improving bounded memory use.
- **Reason:** `rust_xlsxwriter/table01.xlsx` is Apache-2.0/MIT dual licensed and
  already documented in the corpus, so it supplies a typed reading reference
  and a preservation check without a new fixture or dependency. Writing tables
  and structured references remain separate tasks in `docs/TODO.md`.

## 2026-11-29 — Phase 5.3d defined names and rules coexistence

- **Decision:** close Phase 5.3 with a verification-only task. The existing
  `addDefinedName` helper already deduplicates by `(name, sheetIndex)` and all
  setters share that list, so `setDefinedNames`, `setAutoFilter`, `setPrintArea`
  and `setPrintTitles` naturally emit one `<definedNames>` block.
  `tests/unit/tdefinednames.nim` pins that behaviour with a workbook containing
  custom workbook- and sheet-scoped names, all three built-in names, a data
  validation and a conditional formatting rule, then checks the generated XML,
  the streaming reader and a legacy edit/save.
- **Discarded alternative:** add a second writer API that serialises rule
  ranges into separate `<definedNames>` blocks. Excel accepts a single block
  and the current deduplication already prevents duplicates; separate blocks
  would add API surface without fixing a defect.
- **Reason:** no code change was needed to make the features coexist, so a new
  abstraction would be speculative. Reference rewriting after insert/delete
  remains explicitly out of scope until Phase 7.

## 2026-11-29 — Phase 5.3c conditional formatting compatibility

- **Decision:** extend `XlsxCfRule` with `bottom`, `aboveAverage`, `equalAverage`
  and `stdDev` and let `setConditionalFormatting` write the five compatibility
  kinds present in the licensed openpyxl fixture: `containsText`, `top10`,
  `aboveAverage`, `duplicateValues` and `uniqueValues`. `top10` attributes are
  emitted as `percent`, `bottom`, `rank`; `aboveAverage` attributes as
  `aboveAverage`, `equalAverage`, `stdDev`. Only an unrecognised `xcfUnknown`
  rule is rejected. The parity test now writes all 30 fixture blocks back with
  their original x14 extensions.
- **Discarded alternative:** keep compatibility rules opaque and require
  callers to use `writeSheetElement` for them. That would force every typed
  round-trip to fall back to raw XML and would prevent a single
  `setConditionalFormatting` call from reproducing the fixture.
- **Reason:** the fixture already exercises every compatibility attribute
  combination, so the fields are justified by observed data rather than by
  guessing the full ECMA-376 schema. The writer still omits schema defaults,
  and no new fixture or dependency is needed.

## 2026-11-29 — Phase 5.3b conditional formatting core

- **Decision:** add typed conditional formatting records to the streaming
  reader and `setConditionalFormatting` to the writer. The writer supports the
  core rule kinds (`cellIs`, `expression`, `colorScale`, `dataBar`, `iconSet`)
  in their ECMA-376 position and escapes decoded formulas and `text` once.
  `cfvo` and color attributes keep string values so unusual `tint` precision
  and unknown cfvo types survive a typed round-trip. Compatibility rule kinds
  from the licensed openpyxl fixture are recognised by the reader and kept as
  typed enums plus raw `typeText`/`operatorText`, but writing them is deferred
  to 5.3c. Both rule-level and worksheet-level `<extLst>` fragments are opaque
  on write: `extensionXml` and `setWorksheetExtensions` insert caller-supplied
  markup verbatim. A tokenizer depth guard skips x14 subtrees so nested
  `x14:cfRule` elements are not mistaken for core rules.
- **Discarded alternative:** model x14 conditional formatting fully and generate
  its `x14:dataBar` extension from the core rule. That would duplicate a large
  schema with little immediate value and could change opaque options such as
  border colors or axis position. Emitting the original fragment is lossless and
  keeps this task small. A second alternative was to store colors as numbers;
  that would lose raw `tint` text and theme/indexed distinctions.
- **Reason:** `openpyxl/conditional_formatting.xlsx` is MIT licensed and
  already contains every core rule kind, x14 rule extensions and a worksheet
  extension, so no new fixture or dependency is needed. The licensed fixture
  supplies XML parity references; generated rules cover escaped text and custom
  cfvo types that the corpus does not contain.

## 2026-11-29 — Phase 5.3a data validation

- **Decision:** add typed `XlsxDataValidation` records to the streaming reader and
  `setDataValidations` to the writer. The writer emits one `<dataValidations
  count="N">` element in the existing ECMA-376 slot, omits schema defaults,
  and escapes formula and prompt/error text once. As with autoFilter, a reader
  only reports `hasExtensions`; callers who need to rewrite a typed workbook
  can supply a verbatim `<extLst>` through `extensionXml`. The XML tokenizer
  now owns decoded attribute values in each `XlsxXmlAttr` instead of pointing
  all of them at one reusable decode buffer.
- **Discarded alternative:** keep data validation as a raw `writeSheetElement`
  fragment only and let callers build XML strings. That would leave no typed
  read path and repeat escaping mistakes. A second alternative was to reuse
  the shared decode buffer and document that callers must copy attributes
  before asking for the next one; that would silently corrupt elements with
  several escaped attributes, which data validation rules require.
- **Reason:** `libxlsxwriter/data_validation01.xlsx` is licensed and already
  provides a list rule for XML parity, so no new fixture or dependency is
  needed. Missing validation types are generated in tests. The tokenizer fix
  is small, covered by `tests/unit/txmlio.nim`, and preserves the existing
  slice-based API while making decoded attribute reads order-independent.

## 2026-11-29 — Phase 5.2e print areas and titles

- **Decision:** expose `XlsxPrintArea` and `XlsxPrintTitles` on `XlsxStreamSheet`,
  parsed from sheet-scoped built-in defined names while leaving
  `reader.definedNames` unchanged. The writer replaces the single
  `_xlnm._FilterDatabase` string with a deduplicated list of
  `XlsxDefinedName` records and adds `setDefinedNames`, `setPrintArea` and
  `setPrintTitles`. Sheet qualifiers double apostrophes before XML escaping,
  and print ranges are normalised to absolute A1 refs.
- **Discarded alternative:** add print-area/title fields to `XlsxSheet` in the
  legacy API. That would require duplicating the typed views under different
  public names and rewriting preserved workbook DOM on every save, which is
  outside this task. A second alternative was separate `<definedName>` blocks
  per built-in name; ECMA-376 allows only one `<definedNames>` container.
- **Reason:** `openpyxl/hidden_sheets.xlsx` is licensed and already contains
  two print ranges plus a full-row print title, so no new fixture is needed.
  Full-row and full-column title references remain strings because
  `parseCellRange` only understands cell references. Keeping one shared name
  list lets AutoFilter, print settings and custom names coexist without
  changing callers of `setAutoFilter`.

## 2026-11-29 — Phase 5.2d page setup, margins and headers/footers

- **Decision:** add `XlsxPrintOptions`, `XlsxPageMargins`, `XlsxPageSetup` and
  `XlsxHeaderFooter` to the streaming reader, plus `setPrintOptions`,
  `setPageMargins`, `setPageSetup` and `setHeaderFooter` to the writer. The
  reader decodes `oddHeader`/`oddFooter`/`even*`/`first*` text with the XML
  tokenizer; the writer stores the decoded text and calls `addEscapedText`
  once. `XlsxOrientation` and `XlsxPageOrder` include an unspecified value so an
  absent attribute is not turned into an emitted schema default. A printer
  settings `r:id` is written with a namespace declaration scoped to
  `<pageSetup>` instead of changing every generated worksheet root.
- **Discarded alternative:** keep the four elements as raw XML slots only.
  That would not deliver typed read/write functionality and would force callers
  to escape header/footer codes themselves, risking double escaping. A second
  alternative was adding `xmlns:r` to every worksheet root; that would change
  the output of all existing writer tests for an attribute used only by
  printer settings.
- **Reason:** the licensed corpus already covers prefixed tags, `0/1` booleans,
  escaped Cyrillic header codes, `r:id`, Strict-style `paperSize="0"` and
  absent optional attributes, so no new fixture or dependency is needed.
  Writer checks omit schema defaults, matching the earlier 5.2a–5.2c policy;
  XML parity is asserted where a reference fragment uses the same attributes
  (Strict `pageMargins`/`pageSetup` and calamine header/footer text). Legacy
  re-serialises attribute order, so preservation is checked semantically with
  the XML harness rather than by byte equality of the fragment.

## 2026-11-29 — Phase 5.2c hidden rows/columns and outline

- **Decision:** add `collapsed` to `XlsxStreamRow` and `XlsxColumnRange`, plus
  typed `XlsxOutlinePr` and `XlsxSheetFormatPr` read from `<sheetPr>` and
  `<sheetFormatPr>`. The writer gains `setColumns`, `setOutlinePr`,
  `setSheetFormatPr` and an `XlsxWriteRowOptions` overload of `beginRow`/`writeRow`.
  Legacy gains `outlineLevel`/`collapsed` accessors for rows and columns and
  writes those attributes without merging columns that differ in outline state.
  `<outlinePr>` itself is left as a preserved DOM subtree on the legacy path.
- **Discarded alternative:** replace the existing `height` parameters with a
  required options object. That would break callers, so the old signatures are
  kept as delegating overloads. A second alternative was a typed legacy
  `outlinePr` accessor reusing the reader type; it would introduce a duplicate
  public name through `xl.nim` or a dependency from legacy to the reader, so
  the existing raw-subtree preservation is kept instead.
- **Reason:** the corpus already contains licensed fixtures with prefixed
  `<x:outlinePr>`, hidden rows/columns, explicit `outlineLevel="0"` and
  `collapsed="false"`, so the reader defaults can be pinned without new
  binaries. Writer XML is checked with direct assertions, and a legacy
  edit/save/reload test verifies that the outline subtree survives together
  with the new column attributes.

## 2026-11-29 — Phase 5.2b AutoFilter

- **Decision:** add `XlsxAutoFilter`, `XlsxFilterColumn`, `XlsxFilterValues`,
  `XlsxCustomFilters`, `XlsxCustomFilter` and `XlsxFilterOperator` to the streaming
  reader, exposed as `XlsxStreamSheet.autoFilter: Option[XlsxAutoFilter]`. The
  reader reports only *presence* for x14 `<extLst>` because tokenizer events do
  not retain raw markup. The writer adds `setAutoFilter`, which emits the
  `<autoFilter>` fragment through the existing `sekAutoFilter` slot (after
  `sheetData`, so it may be set at any time before `close`) and appends a hidden
  `_xlnm._FilterDatabase` defined name with an absolute A1 reference. Callers
  supply `extensionXml` verbatim for x14 filters; it is validated to be a
  single `<extLst>` fragment without declarations or the worksheet root. The
  A1 range field is named `range` because `ref` is a Nim keyword.
- **Discarded alternative:** store the reader's raw `<autoFilter>` markup and
  replay it verbatim, as done for other raw worksheet elements. That would
  give preservation but no typed criteria for callers and no way to build a
  filter without hand-writing XML. A second alternative was adding the types to
  a new feature module; worksheet metadata already lives in `xlsx/reader`, so a
  separate module would only duplicate exports.
- **Reason:** the corpus has no sheet-level `<autoFilter>` fixture (only a
  leftover `_xlnm._FilterDatabase` name and a table-level filter), so parity is
  checked against a generated reference fragment with entity-encoded values.
  The absolute `_FilterDatabase` reference follows
  `tests/fixtures/calamine/strict_iso_paths.xlsx`. Unknown filter subtrees and
  their extensions are preserved by the OPC and legacy paths; the writer keeps
  only the typed fields it understands and the caller-provided extension XML.

## 2026-11-29 — Phase 5.2a sheet views and panes

- **Decision:** define `XlsxSheetView`, `XlsxPane`, `XlsxSelection`, `XlsxPaneState`
  and `XlsxPanePosition` in `xlsx/reader`. `loadSheetMetadata` parses them on
  tokenizer events alongside dimensions, columns and merges. The writer
  imports those types and exposes `writeSheetViews` plus the `freezePanes`
  convenience helper; both emit one `<sheetViews>` fragment through the
  existing `sekSheetViews` slot. Boolean and integer attributes matching
  their schema defaults are omitted, and whole-number split positions are
  written without a trailing `.0`.
- **Discarded alternative:** extend the legacy DOM only. That would preserve
  views on ordinary edits but give neither bounded-memory reads nor typed
  creation in the streaming writer. A second alternative was a new standalone
  view module re-exported by both layers; it would add another public module
  and duplicate exports for a small group of types that naturally belongs to
  worksheet metadata.
- **Reason:** the reader already owns worksheet metadata parsing, and the
  writer already owns schema-positioned emission. The OPC and legacy paths
  continue to copy unrecognised view attributes and children unchanged, while
  new files get typed frozen or split panes. Parity is checked against the
  openpyxl frozen-pane fixture; typed reads are also checked on the calamine
  date fixture.

## 2026-11-29 — Phase 5.1d writer style integration

- **Decision:** add `XlsxWriteOptions.stylesDocument`. When it is set,
  `XlsxStreamingWriter.registerStyle` calls `XlsxStylesDocument.registerStyle`,
  which compares typed `XlsxStyle` records and appends a `cellXfs` record only
  when no equal one exists. On `close`, the writer serializes that document
  through the span-based DOM, copies its theme to `xl/theme/theme1.xml`, and
  emits the matching content-type override and `rId4` workbook relationship.
  When no document is supplied, the previous independent format registry is
  used and no theme is written. An explicit `"General"` number format compares
  equal to an unset format because both serialize as `numFmtId="0"`.
- **Discarded alternative:** parse `styles.xml` into the writer's empty format
  registry. That would drop `dxfs`, `cellStyles`, `cellStyleXfs`, indexed colors
  and unknown style subtrees, defeating preservation. Reusing the OPC package
  itself was also rejected: the streaming writer creates a new minimal package
  and cannot inherit unrelated parts from the source workbook.
- **Reason:** the span DOM keeps imported style records byte-identical while
  the writer remains constant-memory for worksheet data. The caller owns the
  document lifetime, so no hidden package handle is kept after `close`. Tests
  compare imported records and theme bytes against openpyxl fixtures, including
  164 differential formats, and verify that generated workbooks are readable.

## 2026-11-29 — Phase 5.1c rich strings

- **Decision:** add `src/xlsx/richtext.nim`. A tokenizer-driven collector turns
  `<r><rPr>...<t>` runs into the existing `XlsxRiches` type, so `XlsxStreamCell`
  gains a `riches` field and `richTextCell` writes runs as `<is>` or `<si>`
  according to the writer's string mode. Font properties are parsed directly
  from `<rPr>` child attributes and serialized through a shared
  `serializeFontProperties` helper in `xlsx/writer/styles`, which uses `rFont`
  for runs and `name` for style fonts. Shared strings index a `hasRuns` flag
  per span, so lazy and mmap modes decode run fonts only for strings that
  actually contain runs. Phonetic `<rPh>` text is ignored from both the plain
  value and the runs.
- **Discarded alternative:** introduce a separate run type and serializer only
  for the streaming API, or reparse rich strings with the legacy DOM. The
  former would duplicate the public `XlsxRiches` type; the latter would load whole
  parts into a DOM and break bounded-memory reads. Keeping one serializer for
  `<font>` and `<rPr>` also preserves explicit false flags such as
  `<b val="0"/>` on both paths.
- **Reason:** run parsing on tokenizer events works for complete `<si>`
  fragments and for worksheet chunks with the same result, including 1-byte
  chunks and prefixed namespaces. Tests use the Calamine shared-string and
  ClosedXML inline-rich-text fixtures in all three reader modes and round-trip
  the writer output without a new dependency.

## 2026-11-28 — Writer numbers use Dragonbox round-trip and exact integers

- **Decision:** add `src/xlsx/writer/numbers.nim`. Floats are appended with
  `addFloatRoundtrip` from `std/formatfloat`, which emits the shortest
  round-trip significand and, unlike `$float`, produces the same canonical form
  on Nim 2.0.16 and 2.2.14. Integers are emitted from a fixed 20-byte stack
  buffer; `numberCell` keeps `SomeInteger` inputs exact instead of converting
  them to `float`. Non-finite floats raise `XlsxWriteError`.
  `XlsxWriteOptions.largeIntegersAsText` stores integers outside the exact
  binary64 range (`|value| > 2^53`) as inline or shared strings, so digits that
  Excel would round are preserved. Unsigned integers above `high(int64)` are
  kept as exact decimal text in `XlsxWriteCell.integerText`. The additive
  `XlsxWriteCell.hasInteger` flag distinguishes exact integers without changing
  the public `XlsxWriteCellKind` enum or the observable kind of `numberCell`.
- **Discarded alternative:** keep `$cell.number` and the previous conversion of
  every integer to `float`. That loses digits above 2^53 and emits redundant
  `.0` suffixes. A second discarded alternative was implementing a private Ryu
  formatter: Nim's standard library already ships Dragonbox on both supported
  compilers, and duplicating it would add code and risk without a measured
  benefit. A third was always stringifying large integers; that would silently
  change the cell type of every worksheet.
- **Reason:** the standard formatter is available on both compilers, avoids a
  temporary string, and the measured writer is about 1.10x faster with 5.8%
  smaller output on the numeric benchmark. The opt-in string mode preserves exact
  digits only when requested, keeping the default numeric type. Tests pin the
  canonical output, round-trip every sample bit for bit and verify inline and
  shared string paths.

## 2026-11-28 — Excel limits live in one reusable module

- **Decision:** add `src/xlsx/writer/limits.nim` with the Excel limits (1,048,576
  rows, 16,384 columns, 32,767 characters per cell, 31-character sheet names),
  public validation helpers and `XlsxWriteError`. `stream.nim` imports and
  re-exports it, so the existing public entry points keep the same exception
  type. `openStreamingWriter` validates the sheet name before creating the ZIP,
  `beginRow`/`writeCell` validate coordinates and text before emitting XML, and
  `validateSheetNames` rejects case-insensitive duplicates using
  `std/unicode.toLower`. Character limits count Unicode code points via
  `std/unicode.runeLen`, not UTF-8 bytes.
- **Discarded alternative:** keep ad-hoc checks inside `stream.nim` and compare
  sheet names with `toLowerAscii`. That would duplicate rules in the future
  multi-sheet writer, count multibyte text incorrectly and miss non-ASCII case
  collisions. A second discarded alternative was validating only on `close`,
  which would leave partially written workbooks.
- **Reason:** one small module is a shared contract for all writers, uses only
  the standard library and fails before any bytes are written for a bad sheet
  name or cell. The helpers are public so Phase 5 features can reuse the same
  limits without inventing new error types.

## 2026-11-28 — Worksheet element order comes from one enum

- **Decision:** `XlsxSheetElementKind` in `src/xlsx/writer/stream.nim` declares every
  `CT_Worksheet` child in ECMA-376 sequence. `writeSheetElement` stores each
  supplied XML fragment in an array indexed by that enum; `beginRow` flushes the
  pre-`sheetData` entries in ordinal order and `close` flushes the post-`sheetData`
  entries in the same order. Only `conditionalFormatting` may repeat. The
  buffered bytes are capped at 16 MiB, fragments must start with the expected
  local name (namespace prefixes are stripped) and declarations, the root
  element or a wrong name are rejected.
- **Discarded alternative:** let callers append raw XML fragments directly to
  the output stream in call order. That would emit invalid files whenever a
  feature is added out of schema order, and would make pre-`sheetData` elements
  impossible after the first row. A second discarded alternative was a set of
  unrelated typed setters, one per feature; that would duplicate ordering rules
  across Phase 5 modules instead of centralising them.
- **Reason:** one enum is both documentation and the serializer's ordering
  source, so adding a new feature cannot silently break the schema. Keeping the
  fragments raw lets Phase 5 implement validation, tables, drawings and charts
  without waiting for a new writer API, while validation keeps the stream from
  being corrupted. `sameXml` parity tests compare the result against a canonical
  document built with the schema order.

## 2026-11-28 — Streaming worksheet entries are stored, not deflated

- **Decision:** write the worksheet through a new `XlsxZipStreamEntry` API in
  `src/xlsx/zipwriter.nim`. The local header sets the general-purpose bit 3 and
  `finishEntry` appends a data descriptor with the incremental CRC32, the
  stored size and the uncompressed size. `src/xlsx/reader/stream.nim`-style
  streaming is used on write: rows are appended from a 64 KiB buffer, so peak
  memory is bounded by one row plus that buffer. Text cells use `inlineStr` in
  `wsmInline` mode; `wsmSharedTemp` appends each `<si>` to a temporary file and
  streams `xl/sharedStrings.xml` from it on close. The benchmark in
  `bench/RESULTS.md` measures the legacy writer against both modes.
- **Discarded alternative:** buffer the whole worksheet as a string and call
  `zippy.compress`, as the legacy writer does. It is simpler and produces a
  much smaller file, but peak RSS grows with the sheet (5.3 GiB at 100k rows
  in the measured legacy run). Also discarded: concatenating independent
  deflate streams per chunk, because a ZIP entry is one deflate stream and a
  decoder would stop at the first final block.
- **Reason:** the installed `zippy` 0.10.20 exposes only whole-buffer
  `compress`/`deflate`; it has no incremental deflate API. Implementing one
  inside the core would be a much larger change than the task justifies. The
  stored entry is valid ZIP, opens cleanly in LibreOffice in both string modes
  and gives constant memory; the measured cost is a larger output file
  (34 MiB versus 2.9 MiB for 100k numeric rows). Streaming deflate belongs in
  a later task, together with the optional parallel compression of 3.7.

## 2026-11-28 — Writer style registry reuses `XlsxStyle`

- **Decision:** implement the Phase 3 format registry in
  `src/xlsx/writer/styles.nim` using the existing public `XlsxStyle` value types
  from `xl/legacy`. Deduplicate fonts, fills, borders, number formats and
  complete cell formats with ordered tables, keep the implicit default records
  (one font, two fills, one border, one `xf`) at ids 0, and emit alignment and
  protection as inline children of each deduplicated `<xf>`. The built-in
  format-code table is duplicated locally so the writer does not depend on
  private legacy helpers; a unit test checks the generated document against
  the legacy default `styles.xml`.
- **Discarded alternative:** define a parallel set of writer-only style types.
  It would force every caller to convert between two almost identical APIs and
  duplicate the public style contract. Also discarded: parsing and rewriting
  an existing `styles.xml` in this task, which would need spandom-level
  preservation of unknown children (`dxfs`, `cellStyles`, `colors`).
- **Reason:** deduplicating the complete `XlsxStyle` gives stable `cellXfs` ids in
  constant memory and avoids duplicating the public API. Fresh-workbook
  creation is the first streaming-writer use case; preserving unknown style
  children on edit stays in the legacy path until the preservation tasks of
  Phase 5. The legacy `createStyles` omits `borders@count` by mistake, so the
  parity test normalizes that one attribute instead of copying the bug.

## 2026-11-28 — Streaming differentials and XML end-of-line normalization

- **Decision:** compare the streaming reader against every cell in
  `tests/fixtures/reference.json` with zero curated differences. The tokenizer
  now applies the XML 1.0 end-of-line rule to literal CR and CRLF in text,
  attributes and CDATA; numeric character references such as `&#13;` keep their
  CR. `tests/integration/tdifferential_stream.nim` also rejects non-empty
  streamed cells that are absent from the reference.
- **Discarded alternative:** normalize line endings in the differential test
  only, leaving the tokenizer raw.
- **Reason:** calamine and openpyxl follow the XML specification, so the reader
  must too; the CRLF in `calamine/richtext-namespaced.xlsx:A1` was a real value
  bug, not a test artefact. Normalizing only decoded slices preserves the raw
  buffer and absolute offsets used by spandom for lossless editing. The 0.4 test
  continues to pin the legacy `xl.load` gaps separately.

## 2026-11-28 — Parallel reads use explicit typed threads

- **Decision:** implement `readSheetsParallel` on `std/typedthreads` with one
  `createThread`/`joinThreads` pair per worker. Each worker opens its own
  `XlsxReader`. The callback is a `nimcall` proc that receives an opaque `context`
  pointer; results and errors use `allocShared` memory and are copied back in
  the caller after join. A non-positive `threadCount` means `countProcessors()`.
  Builds without `--threads:on` use a sequential fallback with the same API.
- **Discarded alternative:** `std/threadpool` with `spawn`/`^`, which emits a
  deprecation warning on both supported compilers. Also discarded: a `gcsafe`
  closure capturing a `ref seq` result accumulator. It passed on Linux but
  raced under ORC on macOS arm64 and Windows with Nim 2.0.16, corrupting result
  names and the error sequence.
- **Reason:** raw typed threads add no dependency, are warning-free on both CI
  compilers, and make the isolation boundary (one reader per worker) explicit.
  Passing only a pointer to workers keeps GC-managed references out of the
  cross-thread path, which is required for deterministic behaviour on all CI
  platforms. Worker arguments are explicitly allocated and destroyed after
  `joinThreads`, because `Thread[T]` arguments containing GC references leak
  under ASan.

## 2026-11-28 — Skip worksheet metadata in parallel helpers

- **Decision:** add `XlsxReaderOptions.readSheetMetadata` (default `true`) and set
  it to `false` inside `readSheetsParallel`/`summarizeSheetsParallel`. Their
  callbacks receive rows only, so dimension, column and merge metadata are
  never observed through those APIs.
- **Discarded alternative:** let every worker call `openReader` with the default
  options, which runs `loadSheetMetadata` once per sheet in every worker.
- **Reason:** `loadSheetMetadata` tokenizes the whole worksheet. With the
  default options, one worker took 3.5074 s versus 2.0557 s sequential; after
  skipping the redundant pass, one worker takes 2.0599 s and four workers take
  1.1002 s on the same 4 x 50k-row dataset.

## 2026-11-27 — openpyxl source for the Phase 0 corpus

- **Decision:** use the official Heptapod repository
  `https://foss.heptapod.net/openpyxl/openpyxl` at changeset
  `52c77fdee169dceefc11aceef956aa0367e9759a` for openpyxl fixtures and license
  text.
- **Discarded alternative:** `https://github.com/theorchard/openpyxl` and
  other GitHub mirrors found by repository search.
- **Reason:** the GitHub URLs return HTTP 404, while the Heptapod project is
  reachable, exposes a revision API and its sdist contains the MIT license.

## 2026-11-27 — sanitize fixture document properties

- **Decision:** rewrite `creator`, `lastModifiedBy`, `Company` and `Manager`
  in every committed fixture through `tools/sanitize_fixture.py`; record both
  upstream and committed SHA-256 values in `tests/fixtures/manifest.tsv`.
- **Discarded alternative:** commit upstream files unchanged.
- **Reason:** several upstream test files contain real contributor names and
  company names. `AGENTS.md` forbids committing personal data. Rewriting only
  these metadata fields keeps the spreadsheet parts under test identical to
  upstream and keeps the corpus deterministic.

## 2026-11-27 — libxlsxwriter fixtures are redistributable

- **Decision:** include three `.xlsx` files from `jmcnamara/libxlsxwriter` and
  commit its `License.txt` verbatim.
- **Discarded alternative:** exclude the whole source because GitHub's license
  API classifies it as `NOASSERTION`.
- **Reason:** the repository's own license file is a FreeBSD-style license that
  permits redistribution of source and binary forms when the copyright notice,
  conditions and disclaimer are retained.

## 2026-11-27 — exclude LibreOffice-sourced ClosedXML fixtures

- **Decision:** select only ClosedXML files under `Resource/Examples` and
  `Resource/Other/InlinedRichText`; exclude `Resource/TryToLoad/LO/**` and
  similar LibreOffice-sourced files.
- **Discarded alternative:** include every small `.xlsx` file in the ClosedXML
  test resources.
- **Reason:** the repository-level MIT license does not by itself establish the
  redistribution terms of third-party LibreOffice files. The selected files
  cover empty cells, hidden rows/columns and inline rich text without that
  uncertainty.

## 2026-11-27 — XML parity comparison rules

- **Decision:** `tools/xmlcmp.nim` ignores attribute order, namespace
  declarations, prefix names, comments and formatting whitespace by default.
  Element order, attribute values and non-whitespace text remain significant.
  `--exact-text`, `--keep-prefixes` and `--keep-namespace-declarations` restore
  the stricter behaviour.
- **Discarded alternative:** byte-for-byte XML comparison.
- **Reason:** different generators emit different prefixes, namespace
  declarations and indentation for the same OOXML document. Byte comparison
  would produce false negatives; the options still allow strict inspection.

## 2026-11-27 — Add a `nimble test` task

- **Decision:** define a `test` task in `xlsx.nimble` that runs `nim check` on the
  library and compiles/runs the XML parity unit test and the existing date
  test.
- **Discarded alternative:** keep invoking `nim c -r` manually.
- **Reason:** `AGENTS.md` requires `nimble test` after every change, but the
  baseline package defined only `example` and `sweep`. This documents the
  reference command change required by section 4.

## 2026-11-27 — Differential reference source and normalization

- **Decision:** precompute `tests/fixtures/reference.json` with calamine 0.38.0
  as the canonical numeric/date source and check every cell against openpyxl
  3.1.5. Raw dumps from both readers are retained. Source disagreements are
  curated in `differential_expectations.json` with a reason and a target task.
- **Discarded alternative:** generate the expected values only with openpyxl.
- **Reason:** openpyxl 3.1.5 exposes no sheets for Strict OOXML fixtures and
  treats elapsed-time formats as `timedelta`, while calamine reads both. Using
  two independent readers and recording their disagreements avoids mistaking a
  reference-tool limitation for an `xl` bug.

## 2026-11-27 — Curate baseline differential gaps instead of blessing them

- **Decision:** `tests/integration/tdifferential.nim` allows only the exact
  differences recorded in `differential_expectations.json`: Strict OOXML sheets
  invisible to `xl`, direct inline `<t>` strings dropped, and booleans returned
  as raw `1`/`0`. Each entry pins the expected and observed value and must be
  consumed exactly once.
- **Discarded alternative:** skip fixtures that `xl` reads differently.
- **Reason:** skipping hides regressions. A curated gap is visible, assigned to
  a later phase, and fails the test if it disappears or changes.

## 2026-11-27 — Fix non-terminating relationship ID allocation

- **Decision:** increment `n` in `XlsxRels.nextId` (`xl.nim`) after a collision.
- **Discarded alternative:** exclude the affected fixture from the differential
  corpus.
- **Reason:** `nextId` looped forever whenever `rId<len+1>` was already used,
  for example in `closedxml/inlined_richtext.xlsx` (IDs `rId3` and `rId6`).
  The one-line fix has no API impact and keeps the differential test from
  hanging.

## 2026-11-27 — Keep baseline benchmark dependencies outside the repository

- **Decision:** `bench/setup.sh` downloads and builds calamine 0.38.0,
  rust_xlsxwriter 0.104.0, libxlsxwriter 1.2.5, xlsxio 0.2.37 and OpenXLSX
  0.5.1 in `${BENCH_DEPS_DIR:-/tmp/opencode/bench-deps}`, outside the repository.
- **Discarded alternative:** vendor those sources into `bench/` or add Nim
  bindings as package dependencies.
- **Reason:** the baseline must compare independent implementations without
  changing the dependency graph of the core library. The script verifies
  download checksums and records the pins in `bench/RESULTS.md`.

## 2026-11-27 — Build OpenXLSX against system packages

- **Decision:** patch only the downloaded benchmark copy of OpenXLSX 0.5.1
  from `pugixml::static` to `pugixml::pugixml`, and configure with
  `CMAKE_POLICY_VERSION_MINIMUM=3.5`, `OPENXLSX_LOCAL_PACKAGES_ONLY=ON` and
  `OPENXLSX_ENABLE_LIBZIP=ON`.
- **Discarded alternative:** let CMake fetch miniz and other dependencies with
  `FETCH_DEPS_AUTO`.
- **Reason:** the fetched miniz 3.0.2 uses `cmake_minimum_required` below 3.5,
  which CMake 4.5 rejects, and the installed pugixml package exports
  `pugixml::pugixml`, not `pugixml::static`. This keeps the benchmark build
  reproducible with system packages.

## 2026-11-27 — Link xlsxio benchmarks against shared libraries

- **Decision:** link `read_xlsxio` and `write_xlsxio` against
  `libxlsxio_read.so`/`libxlsxio_write.so` plus `-lminizip -lexpat -lz`.
- **Discarded alternative:** link the static `libxlsxio_*.a` files.
- **Reason:** the static archives contain unresolved `unz*` references because
  the distribution expects minizip separately. The shared libraries carry the
  correct dependencies and produce a working reader and writer.

## 2026-11-27 — Measure benchmarks in isolated child processes

- **Decision:** `bench/bench.py` runs each command through `bench/time_one.py`,
  records wall time with `perf_counter` and peak RSS with
  `getrusage(RUSAGE_CHILDREN)`, then keeps the fastest sample.
- **Discarded alternative:** use `/usr/bin/time -v` or a single long-lived
  runner process.
- **Reason:** `/usr/bin/time` is not installed in this environment, and a fresh
  child makes `ru_maxrss` attributable to exactly one benchmark command.

## 2026-11-27 — Run baseline benchmarks at increasing levels

- **Decision:** `bench/bench.py` measures 10k, 100k and 1m rows (always 10
  columns), writes `results.json` after every command and merges results from
  partial runs. The default level set is 10k and 100k; 1m is requested with
  `--levels 1m`.
- **Discarded alternative:** run only the required 1m dataset in one long pass
  and write results at the end.
- **Reason:** a first 1m pass took more than six minutes and the baseline `xl`
  writer was killed at about 9 GiB RSS (signal 9). Smaller levels expose the
  scaling trend quickly and preserve completed measurements if a run is
  interrupted. The 1m level remains available for the required baseline.

## 2026-11-27 — Reuse cached benchmark measurements

- **Decision:** `bench.py run` skips measurements already present in
  `results.json`; `--force` repeats them. Each command also has a configurable
  timeout, lowered to 120 seconds for the progressive comparison.
- **Discarded alternative:** rerun the whole matrix after every interruption.
- **Reason:** OpenXLSX writing 100k string rows took more than nine minutes with
  its row-iterator API. Reusing cached entries keeps an anomalous library slow
  without replaying every healthy measurement; a timeout records the anomaly as
  a failed sample instead of blocking the rest of the matrix.

## 2026-11-27 — Use the numeric dataset for the 1M level

- **Decision:** run the full reader/writer matrix at 1,000,000 rows only for the
  `numbers` dataset; keep `strings` and `dates` at 10k and 100k.
- **Discarded alternative:** run all three 1M datasets for every library.
- **Reason:** the first full 1M pass exceeded six minutes and killed the `xl`
  writer at about 9 GiB RSS. OpenXLSX string writing is already pathological at
  100k. The numeric 1M workload still demonstrates the required scale and the
  memory gap, while the smaller levels show how each dataset type scales.

## 2026-11-27 — Set the minimum supported Nim version to 2.0.16

- **Decision:** require `nim >= 2.0.16` in `xlsx.nimble` and validate that version
  in CI together with 2.2.14.
- **Discarded alternative:** keep the inherited `nim >= 1.6.0` requirement.
- **Reason:** the test harness imports `std/syncio`, which Nim 1.6.20 does not
  provide. A clean Nim 2.0.16 environment with only the declared dependencies
  passes `nimble test`; 2.0.16 is the oldest tested toolchain, so the package
  metadata now reflects reality.

## 2026-11-27 — Install Nim in CI with the official choosenim script

> Superseded by the 2026-11-28 decision below.

- **Decision:** `.github/workflows/test.yml` installs pinned Nim versions with
  `https://nim-lang.org/choosenim/init.sh` and adds `~/.nimble/bin` to
  `GITHUB_PATH`.
- **Discarded alternative:** use third-party setup-Nim GitHub Actions.
- **Reason:** the official script supports Linux, macOS and Windows, and the
  version is pinned through `CHOOSENIM_CHOOSE_VERSION`. No extra action
  dependency has to be trusted or maintained.

## 2026-11-27 — Run sanitized tests on Linux

- **Decision:** a separate `sanitizers` job runs `nimble test` with
  `-d:useMalloc`, AddressSanitizer and UndefinedBehaviorSanitizer. Leak checks
  are disabled because the objective is memory-safety and undefined behaviour,
  not allocator accounting.
- **Discarded alternative:** add sanitizer flags to the normal OS matrix.
- **Reason:** sanitizer builds are slower and platform-sensitive. A dedicated
  Linux job keeps the normal matrix fast while satisfying the security
  requirement.

## 2026-11-27 — Copy compressed bytes on save

- **Decision:** `xl/zipwriter.nim` writes local headers with final CRC and
  sizes, `addRaw` copies a source entry's compressed bytes verbatim and
  `addEntry` compresses only newly serialized content. `XlsxOpcPackage.save`
  iterates the source directory, rewrites dirty parts and copies everything
  else; saving to the same path goes through a temporary file.
- **Discarded alternative:** delete and recreate the whole ZIP on every save
  by inflating every part and calling `zippy.compress` again.
- **Reason:** the lossless requirement is about part bytes, but recompression
  also costs time and can change the compressed representation of parts we do
  not understand. Copying compressed bytes preserves them exactly and avoids
  that work. Classic ZIP sizes are checked at write time; ZIP64 writing is
  deliberately out of scope for this task and raises a clear error.

## 2026-11-27 — OPC layer with raw-byte parts

- **Decision:** `xlsx/opc.nim` reads `[Content_Types].xml` and `.rels` parts with
  `std/xmlparser` as an initial bridge, indexes all other parts by normalized
  name and returns their unmodified bytes through `readPart`. Internal
  relationship targets are resolved relative to the source part, external ones
  are kept verbatim, and names are matched case-insensitively.
- **Discarded alternative:** parse and re-serialize every XML part eagerly with
  a generic DOM.
- **Reason:** lossless editing requires that parts we do not understand remain
  byte-identical. Parsing only the two small OPC metadata kinds keeps the
  critical path free of DOM allocations while still giving callers resolved
  relationships. The plan already allows `std/xmltree` as a bridge until the
  DOM-free tokenizer from task 1.4 is available.

## 2026-11-27 — Streaming ZIP reader with own inflate

- **Decision:** `xlsx/zipio.nim` opens archives with `std/memfiles`, parses the
  central directory (including ZIP64) without copying entry data, and inflates
  each entry on demand into a caller-provided buffer with a fixed 32 KiB history
  window. The reader also validates CRC32 incrementally with slicing-by-8,
  rejects unsafe paths and enforces configurable resource limits. `readEntry`
  is a convenience wrapper for small parts; streaming callers use `openEntry`
  and `read`.
- **Discarded alternative:** keep using `zippy`'s `openZipArchive`/`extractFile`.
- **Reason:** the installed zippy 0.10.20 uses mmap for the archive but
  `extractFile` inflates the whole entry into a `string`, and its public
  `zippy/inflate.nim` only exposes the non-incremental `inflate(dst, src, len,
  pos)` API. Phase 1 requires bounded memory while reading sheet XML, so we
  implemented streaming inflate locally instead of adding a dependency or
  waiting for an upstream zippy API change. The new module is additive and
  imported only by tests for now; the existing public API is unchanged.

## 2026-11-27 — Freeze the public API with golden tests

- **Decision:** record `3f4a3ee50eff48e03502a6d3a5dc335ff9ba00b6` in
  `upstream/BASELINE.md`, noting that this repository is the fork itself and has
  no separate `upstream/xl/` copy. `tests/contract/tgolden.nim` derives
  assertions from the baseline examples and `tests/dates/tdates.nim`, then
  exercises the same public API through a save/load round trip. The test runs as
  part of `nimble test`.
- **Discarded alternative:** execute the baseline examples unchanged and compare
  their generated workbooks with a stored binary blob.
- **Reason:** most baseline examples only call the API without asserting the
  result, and their timestamps or random data make binary files unstable. A
  round-trip test with explicit value assertions pins observable behaviour
  while remaining deterministic and portable across the CI matrix.

## 2026-11-28 — Install Nim in CI with setup-nim-action

- **Decision:** `.github/workflows/test.yml` uses
  `jiro4989/setup-nim-action@v2` with `nim-version` and `repo-token` in both the
  OS matrix and the sanitizer job. The `test` workflow status badge with
  `branch=main` is displayed in `readme.md`.
- **Discarded alternative:** keep installing Nim with the official
  `choosenim/init.sh` script.
- **Reason:** on `windows-latest`, choosenim 0.8.16 fails before compilation with
  `could not find symbol: SSL_library_init`. The setup action installs the same
  pinned Nim versions without that failure; all six matrix jobs and the
  sanitizer job pass. The badge makes the current CI state visible in the
  repository front page.

## 2026-11-28 — Keep the own XML tokenizer and span-based DOM

- **Decision:** `xlsx/xmlio/tokenizer.nim` stays on the streaming critical path and
  `xlsx/xmlio/spandom.nim` handles small editable parts. `bench/bench_xmlio.py`
  regenerates a 1,000,000-row × 10-column `sheet.xml` (335 MB) and a 1,000-sheet
  small part, measures each parser three times through `bench/time_one.py` and
  writes `bench/xmlio_results.json`. Best samples on this machine:

  | Parser | Input | Wall time | Peak RSS |
  | --- | --- | ---: | ---: |
  | own tokenizer | sheet.xml, 1M rows | 1.99 s | 16,340 KB |
  | `std/parsexml` | sheet.xml, 1M rows | 1.43 s | 16,424 KB |
  | own spandom | sheets.xml, 1,000 sheets | 0.0023 s | 16,524 KB |
  | `std/xmltree` | sheets.xml, 1,000 sheets | 0.0044 s | 16,268 KB |

- **Discarded alternative:** use `std/parsexml` for the sheet stream and
  `std/xmltree` for small parts; add `smelly` and compare against it.
- **Reason:** the decision gate requires a comparison with `smelly`, but
  `smelly` is not installed in `~/.nimble/pkgs2` and adding it would violate the
  "no new dependencies without justification" rule, so the benchmark compares
  against the standard-library parsers instead and records the deviation. The
  own tokenizer is about 1.4× slower than `std/parsexml` on this simple numeric
  sheet, but `std/parsexml` has no incremental chunk API and does not expose
  borrowed slices with OOXML `_xHHHH_` decoding, Strict namespace handling and
  synthetic end events for self-closing tags. Those features are required by
  the streaming reader, so the tokenizer is kept for streaming only. Spandom is
  about 1.9× faster than `std/xmltree` on the small part and preserves untouched
  subtrees as raw bytes, which is required for lossless editing. The benchmark
  also exposed two chunk-boundary bugs in the tokenizer (`<` at the end of a
  chunk and a split attribute name); both are fixed and covered by regression
  tests. If `smelly` becomes available, rerun the gate before changing this
  decision.

## 2026-11-28 — Move the implementation under `src/`

- **Decision:** the baseline implementation is now `src/xlsx/legacy.nim`, the
  public package entry point is `src/xlsx.nim` (which imports and exports
  `xl/legacy`), and the Phase 1 core modules live under `src/xlsx/`. A small
  repository-root `xl.nim` re-exports the same implementation so that direct
  compilation from a checkout keeps working. Internal tests and benchmarks now
  point at `../../src/xlsx/...`; `tests/contract/tsrc.nim` verifies that the
  `src/` entry point exports the frozen API.
- **Discarded alternative:** leave the implementation at the repository root and
  add only a re-export under `src/`, or delete the root shim entirely.
- **Reason:** Nimble uses `src/` as the package source directory, so examples
  and installed users resolve `import xlsx` to `src/xlsx.nim`. Moving the real code
  there makes the new layout effective without changing any public symbol:
  `tests/contract/tgolden.nim` still passes unchanged through the root shim,
  `tsrc.nim` passes through `src/xlsx.nim`, and all examples build. Keeping the
  root shim avoids breaking contributors who compile tests with `--path:.`
  instead of Nimble.

## 2026-11-28 — Compare round-trips at the ZIP-entry level

- **Decision:** `tests/integration/troundtrip.nim` verifies lossless saves by
  comparing entry names, kinds, compression methods, CRCs and both raw
  compressed and inflated bytes for every clean entry. The dirty workbook part
  is selected from the fixture list, and the cell-edit case discovers the first
  worksheet through the workbook relationships instead of assuming
  `xl/worksheets/sheet1.xml`. It also covers an in-place save.
- **Discarded alternative:** compare the whole `.xlsx` file byte for byte, or
  only compare values read back through the public API.
- **Reason:** the writer intentionally rebuilds local headers and the central
  directory, so whole-file equality would fail even when every part is intact.
  Comparing raw compressed entry bytes proves that clean parts are copied
  without inflation/recompression, while inflated bytes prove the package is
  still readable. Relationship lookup also works for fixtures whose first
  worksheet is not named `sheet1.xml`.

## 2026-11-28 — Add an additive streaming reader API

- **Decision:** `src/xlsx/reader.nim` exports `openReader`, `XlsxReader`,
  `XlsxStreamSheet`, `iterator rows`, and typed `XlsxStreamCell`/`XlsxStreamRow`
  objects. `XlsxOpcPackage.openPartStream` exposes the Phase 1 streaming ZIP
  reader for worksheet parts. Shared strings are resolved from an in-memory
  table in this first iteration; numeric/date values keep their XML text form
  until tasks 2.3 and 2.4 add styles-based date conversion and shared-formula
  expansion.
- **Discarded alternative:** change `xl.load` and the existing `iterator cells`
  to become lazy, or expose a single overloaded `rows` on `XlsxSheet`.
- **Reason:** the frozen golden contract requires the original workbook model to
  keep working exactly as before. A separate entry point can grow the three
  sharedStrings modes and the remaining Phase 2 features without changing the
  meaning of existing calls. Streaming `sheetData` through the tokenizer avoids
  building a worksheet DOM, and gap cells with generated A1 references make
  `row.cell(...)` usable without a separate dimension scan.

## 2026-11-28 — SharedStrings storage modes

- **Decision:** `openReader(path, XlsxReaderOptions(sharedStrings: ...))` selects
  `ssmMemory` (default), `ssmLazy` or `ssmMmap`. All modes index `<si>` spans
  with absolute offsets from the streaming tokenizer and decode `<t>` text on
  demand, skipping phonetic `rPh` runs. `ssmMmap` inflates the part in 64 KiB
  chunks to a temporary file created with `createTempFile`, maps it with
  `std/memfiles`, and removes it in `close`. `XlsxReaderOptions.tempDir` makes the
  location testable. No new dependency was needed.
- **Discarded alternative:** keep only one in-memory table, or memory-map the
  original compressed ZIP entry and inflate spans on each access.
- **Reason:** the default preserves the 2.1 behaviour and the frozen contract;
  lazy and mmap modes bound memory for large shared string tables. Inflating
  once to a temporary file avoids repeated DEFLATE work and gives stable byte
  ranges for spans. The tokenizer now strips the UTF-8 BOM once and tracks
  `baseOffset`, so spans stay correct across chunk compaction.

## 2026-11-28 — Streaming date conversion

- **Decision:** the streaming reader marks numeric cells as `sctDate` when their
  `cellXfs` entry uses a built-in date/time `numFmtId` (14–22 or 45–47) or a
  custom format code that contains unquoted date/time tokens. It reads
  `workbookPr/@date1904` once in `openReader`, exposes it as
  `XlsxStreamCell.date1904`, and converts values through `dateTimeValue` and
  `timeValue`. Serials use UTC (`1899-12-31` plus the Excel leap-year
  correction for serials ≥ 60, or `1904-01-01` in the 1904 system); ISO
  `t="d"` values are parsed as UTC and timezone offsets are normalized to UTC.
  Serials outside Excel's representable range and malformed ISO values raise
  `XlsxXmlFormatError` with the cell reference.
- **Discarded alternative:** reuse the legacy `XlsxCell.date` conversion (fixed
  1900 system, local time zone, no style lookup), or treat every numeric cell
  as a date when its format is unknown.
- **Reason:** the frozen golden API must remain unchanged, while calamine
  0.38.0 is the canonical differential source: it reports the elapsed-time
  cell in `calamine/date.xlsx` as `1900-01-10T15:10:10`, whereas openpyxl
  returns a `timedelta`. Following calamine keeps the streaming reader aligned
  with the recorded reference. Explicit UTC avoids the local-time ambiguity of
  the legacy API, and style-based detection avoids misclassifying ordinary
  numbers. The heuristic ignores quoted literals and bracket sections so that
  codes such as `"days"` or `[Red]` are not treated as dates; elapsed-time
  formats are intentionally included because Excel stores them as serials.

## 2026-11-28 — Streaming formula metadata and shared-formula expansion

- **Decision:** `XlsxStreamCell` gained `formulaType` (`sftNone`, `sftNormal`,
  `sftShared`, `sftArray`), `formulaRef`, `sharedIndex`, `hasFormula` and
  `cachedValue`. The reader caches shared masters per sheet in a table keyed by
  `si` and expands each dependent by translating relative A1 references from
  the top-left cell of the master's `ref` range. Translation preserves `$`
  markers and the original letter case, and leaves quoted strings, quoted sheet
  names, function names, defined names and bracketed structured references
  unchanged. Array formulas keep their `ref` on the master cell; dependent
  cells in the array range remain ordinary value cells.
- **Discarded alternative:** expose the raw `<f>` text and let callers expand
  shared formulas, or build a workbook-wide map of formula cells before
  streaming.
- **Reason:** the baseline API only stores raw formula text and cannot represent
  shared/array metadata; the golden contract requires that model to stay
  unchanged. Masters always precede dependents in ECMA-376 sheet order, so a
  per-sheet table is enough and keeps memory bounded by the number of shared
  groups rather than by the number of rows. Expanding in the reader gives each
  streamed cell the same usable formula text that Excel would show in the
  formula bar. `cachedValue` is an explicit alias for the cell value so callers
  do not have to rely on the cell type to find the stored result.

## 2026-11-28 — Streaming sheet metadata

- **Decision:** `openReader` parses workbook sheet states and defined names with
  the existing tokenizer, then performs one bounded pass over each worksheet to
  collect `<dimension>`, `<cols>` and `<mergeCells>`. `XlsxStreamRow` receives
  `hidden` and `outlineLevel` from each `<row>` while rows are streamed. Public
  helpers are `isHidden` (sheet, row or column), `isColumnHidden`,
  `definedNamesFor` and `mergedRangeAt`. Ranges are normalized into
  `XlsxCellRange` with zero-based inclusive bounds, and column spans into
  `XlsxColumnRange`.
- **Discarded alternative:** parse metadata only while yielding rows and expose
  it after iteration, or load each worksheet into a DOM to read its header and
  footer.
- **Reason:** merged cells occur after `sheetData`, so a single row pass cannot
  make them available before iteration starts. A tokenizer pass that ignores
  cell text keeps memory independent of sheet size, even though it adds one
  extra read of each part; this preserves bounded memory and avoids a second
  parser. Normalized bounds make hidden-column and merge lookups cheap without
  repeating A1 parsing for each cell. Column ranges are kept in document order
  so later definitions override earlier ones, matching worksheet semantics.

## 2026-11-28 — Adopt an internal Eisel-Lemire float parser for streaming

- **Decision:** `src/xlsx/private/fastfloat.nim` parses numeric cells in the
  streaming reader with a Clinger fast path for short decimals and the
  Eisel-Lemire core adapted from `fast_float` (Apache-2.0,
  https://github.com/fastfloat/fast_float). The 128-bit power table is kept in
  `fastfloat_table.nim` and generated from the upstream table. Non-decimal
  forms (`inf`, `nan`), inputs with more than 19 significant digits and rare
  ambiguous conversions fall back to `strutils.parseFloat`, which uses the
  platform `strtod`. The public API is unchanged: only `numberValue`, date
  serial conversion and column-width parsing inside the reader call
  `parseFloatFast`.
- **Discarded alternative:** keep `strutils.parseFloat` everywhere, or replace
  it unconditionally with a hand-written Eisel-Lemire parser without a
  correctness fallback.
- **Reason:** `bench/nim/bench_number_parse.nim` measured 1,000,000 values per
  dataset (best of three repeats): 0.0194 s vs 0.0180 s for common
  `[+-]whole.cents` numbers (1.08x) and 0.2044 s vs 0.0495 s for scientific
  notation (4.13x). The new parser is never slower and is much faster outside
  the short-decimal case. `tests/unit/tfastfloat.nim` matches C `strtod` bit
  for bit on one million random decimals plus subnormal, overflow, signed-zero
  and long-mantissa edge cases, so the fallback keeps correctness where the
  fast algorithm alone would need a big-integer tie break. The adaptation uses
  the Apache-2.0 `fast_float` algorithm and table; attribution and the license
  text are in `NOTICE` and `licenses/fast_float-LICENSE-APACHE`.

## 2026-11-28 — Parallel block DEFLATE for streamed entries

- **Decision:** `xl/zipdeflate.nim` compresses independent 1 MiB blocks with
  `zippy.compress(..., dfDeflate)`, clears `BFINAL` in non-final blocks and
  appends an empty stored block to realign the bit stream. The marker is chosen
  by inflating the candidate with the small-buffer streaming decoder in
  `xlsx/zipio.nim`, which also verifies length and CRC32. `XlsxZipDeflateEntry`
  compresses up to eight blocks in parallel and writes them in input order.
  `XlsxWriteOptions.compression` enables this by default; `compression: false`
  restores stored entries. The default block size is 1 MiB and the default
  worker count is `min(countProcessors(), 8)`.
- **Discarded alternative:** keep the stored streamed entry. It is fastest but
  produced a 31.3 MiB file for 100k numeric rows and 333.5 MiB for 1M rows.
  A second rejected alternative was buffering the whole worksheet and calling
  `zippy.compress` once: the isolated benchmark needed 1.3 GiB RSS for 1M rows
  and 2.9–4.3 s, versus 0.465–0.490 s for eight parallel blocks. A C `zlib`
  incremental binding would avoid joining blocks but adds a mandatory native
  dependency, which the core design forbids. Forking zippy's private encoder to
  expose its bit position would remove the verification pass but would copy
  ~470 lines of another project into the core for a small gain.
- **Reason:** the isolated upper-bound benchmark in
  `bench/nim/bench_compress_blocks.nim` measured 100k rows at 0.414–0.424 s for
  a whole buffer, 0.417–0.426 s for serial blocks, 0.111–0.114 s for four
  workers and 0.059–0.063 s for eight; at 1M rows whole-buffer and serial
  compression took 2.9–4.3 s versus 0.465–0.490 s with eight workers. The
  integrated writer confirms the benefit after marker verification: 100k rows
  took 0.646 s with one worker and 0.259 s with eight (2.5x), with output
  reduced 11.1x versus stored. With 1 MiB blocks peak RSS is ~44 MiB at 100k
  and ~48 MiB at 1M; 4 MiB blocks reached ~231 MiB at 100k for a 0.3% size
  improvement, so 1 MiB is the default. Memory is bounded by workers × block
  size, not by row count.

## 2026-11-28 — No caller-owned GC references in parallel read workers

- **Decision:** `ParallelJob` carries the worksheet path and `tempDir` as shared
  C strings (`cstring` allocated with `allocShared`). Each worker converts them
  back to its own `string` values before calling `openReader`, and the job is
  kept as a pointer so its fields are never copied into worker-owned GC memory.
  Workers call `GC_fullCollect()` before exiting to release the thread-local ORC
  root array.
- **Discarded alternative:** keep `path: string` and `XlsxReaderOptions` by value
  in `ParallelJob` and rely on ORC atomic reference counts and foreign free
  lists, as the earlier fixes for error reporting did.
- **Reason:** a Windows/Nim 2.0.16 CI run crashed in `addToSharedFreeList` while
  releasing the worker error slot after a callback failure. The worker had
  copied the caller's `path` string into its own stack (and `XlsxReader` stores it
  again in `XlsxOpcPackage.path`), so the same allocation was released from a
  different thread. The failure was intermittent: the identical commit passed
  CI on the task branch and on a rerun. Passing raw shared strings removes the
  cross-thread GC traffic entirely. The updated `tests/integration/tparallel.nim`
  repeats the failing error path 25 times with a non-empty `tempDir` and also
  verifies mmap-mode reads, and ASan/UBSan now reports no leaks for this test.


## 2026-11-28 — Writer XML parity by projection

- **Decision:** `tests/integration/tparity.nim` compares XML generated by the
  streaming writer with Excel-authored fixtures using the Phase 0 harness. Each
  test projects both documents onto the subset of elements and attributes the
  writer owns, resolves shared-string indices to text and canonicalises numeric
  text with the writer's round-trip formatter. A coverage matrix and the exact
  projections are recorded in `tests/PARITY.md`.
- **Discarded alternative:** compare complete worksheet and package parts, or
  precompute golden XML files from the fixtures and compare them byte for byte.
- **Reason:** Excel fixtures contain optional parts and attributes the writer
  deliberately does not emit yet (themes, calc chains, sheet views, page
  margins, revision metadata), and numeric lexical forms differ even when the
  binary64 value is identical. Projection makes the comparison fail only on
  differences in features the writer claims to implement. The harness already
  ignores attribute order, prefixes and whitespace, so no new dependency is
  needed. This task found a genuine content-type mismatch for
  `docProps/app.xml`; the writer now uses the ECMA-376 value shared by Excel and
  the legacy writer.

## 2026-11-28 — Phase 4.1 type mapping API

- **Decision:** `toSheet[T](items: seq[T], includeHeader = true)` builds an
  `XlsxSheetData` value: a header row plus typed `XlsxSheetCell` values.
  `writeSheet(writer, data)` registers any pending style and streams it through
  the existing constant-memory writer. `fromSheet[T](sheet: XlsxStreamSheet,
  hasHeader = true)` consumes the first row as a header and returns `seq[T]`.
  Headers default to field names, match case-insensitively and can be renamed
  with `{.xlColumn: "Name".}`; with `hasHeader = false` declaration order is
  used. Only direct object/tuple fields are mapped. `Option[T]` maps to an
  explicit empty cell and back to `none`/`some`. `DateTime` and `Time` are
  converted to UTC Excel serial numbers with a `yyyy-mm-dd hh:mm:ss` format;
  reading also accepts ISO `t="d"` text and plain serial text. Dates before
  1900-01-01 and serials outside the Excel range fail with `XlsxTypeMapError`.
- **Discarded alternative:** have `toSheet` return `seq[seq[XlsxWriteCell]]`
  directly and rely on style id `14`. The registry assigns ids dynamically, so
  a fixed built-in id would either be absent from `styles.xml` or collide with
  a registered custom format. Another rejected option was storing dates as ISO
  strings: Excel would not sort or filter them as dates, and the writer has no
  `t="d"` cell kind.
- **Reason:** the type mapping layer sits above both the reader and the writer,
  so it cannot know a writer's registry while `toSheet` runs. `XlsxSheetCell`
  carries the computed `XlsxWriteCell` and an optional `XlsxStyle`; `writeSheet`
  resolves the style through `registerFormat` just before writing each row.
  This keeps `toSheet` pure, lets the writer deduplicate styles and avoids
  changing the existing `writeRow` API. `none` needs a real empty cell, so
  `XlsxWriteCellKind` gains an additive `wckEmpty` value and `emptyCell()` emits
  `<c r="..."/>`.
- **Nim limitation:** Nim 2.0.16 and 2.2.14 reject user pragmas with arguments
  (`invalid pragma: xlColumn: "Full Name"`; `user pragma cannot have
  arguments`). The `xlType:` macro therefore removes `{.xlColumn: "Name".}`
  from the field before semantic analysis and emits an `xlColumnName` overload
  returning the requested label. The requested pragma syntax is preserved
  inside `xlType:` blocks, and plain types without the pragma need no wrapper.
  Nim also rejects pragmas on tuple fields at the parser level, even without
  arguments, so tuple headers must be renamed by declaring an explicit
  `xlColumnName(T: typedesc[TupleType], field: string)` overload; the
  `xlColumnName` lookup is intentionally unbound so caller overloads resolve.

## 2026-11-28 — Parallel reader error slots

- **Decision:** `readSheetsParallel` allocates one fixed-size `ErrorSlot`
  (1024 bytes) per worker before spawning threads. Workers copy their error
  text into their own slot with `copyMem`; the caller builds `string` values
  from the slots after `joinThreads` and frees the array it allocated. The job
  carries only scalar reader options (`sharedStrings`) and C strings, and each
  worker builds its own `XlsxReaderOptions`.
- **Discarded alternative:** keep `allocShared` in `storeFailure` and free the
  message in the caller. Another option was to store the message in a
  `Thread`-local variable, but that would require changing the callback API to
  return values through shared memory.
- **Reason:** with Nim 2.0.16, `--threads:on` and `--mm:orc`, `allocSharedImpl`
  and `deallocSharedImpl` fall through to `allocImpl`/`deallocImpl`, i.e. the
  calling thread's heap. A pointer allocated in a worker and freed in the
  caller therefore corrupted the caller's free list (`addToSharedFreeList`
  SIGSEGV) and made the Windows CI job fail intermittently. Caller-owned slots
  remove the cross-thread free entirely and add only 1 KiB per worker.

## 2026-11-28 — Phase 4.2 font-free autofit

- **Decision:** `xlsx/util/autofit.nim` embeds one-byte glyph advances for
  printable ASCII in Calibri 11 and Arial 11. Other code points use the font's
  default advance and CJK ranges use twice that advance. Column widths follow
  the ECMA-376 formula `Truncate((pixels + padding) / maxDigitWidth * 256) /
  256`, clamped to Excel's `8.43 .. 255` character range. Row heights are the
  maximum number of explicit line breaks multiplied by 15 points, capped at
  409.5. `writeSheet` applies both sizes when passed
  `XlsxAutoFitOptions(enabled: true)`; direct writer users can call
  `setColumnWidths` and pass a `height` to `writeRow`.
- **Discarded alternative:** read installed font metrics through a system API
  or add a font dependency. That would make generated files platform-dependent
  and violate the "no mandatory C bindings, no new dependency" rules. Another
  option was to count characters only, but proportional fonts make that wrong
  for strings such as `iiii` versus `WWWW`.
- **Reason:** the embedded tables make autofit deterministic and portable at a
  cost of 190 bytes of constants. The writer stays constant-memory: column
  widths are emitted before `sheetData` and row heights are written with each
  row, so no extra pass over the file is needed.

## 2026-11-28 — Phase 4.3 command-line utilities

- **Decision:** `tools/xl_cli.nim` implements `info`, `dump`, `to-csv`, `diff`
  and `validate` on top of the existing streaming reader and writer. Every
  command is a pure function returning text (and, where applicable, an exit
  code); `runCli` only dispatches and writes to stdout/stderr. Exit codes are
  0 for success, 1 when `diff` finds differences and 2 for usage/read errors.
  `--sheet` accepts a worksheet name or a one-based index. CSV fields are
  quoted only when they contain a comma, quote or line break. `diff` keys are
  `<zero-based sheet index>!<A1>` and compares cell kind, value and formula.
- **Discarded alternative:** spawn external processes in the tests and parse
  their stdout. That would make the suite platform-dependent and harder to
  debug, especially on Windows. Another option was to add a CLI argument
  parsing dependency; the five commands need only a hand-written scanner.
- **Reason:** pure functions keep the tests fast and deterministic while the
  executable remains a thin adapter. No new dependency is introduced, and the
  CLI exercises the same public reader API that library users call.

## 2026-11-28 — Phase 4.4 compatibility documentation

- **Decision:** `docs/COMPAT.md` is the authoritative Phase 4 feature matrix.
  It separates the legacy DOM edit path, the OPC raw part path and the new-file
  streaming path, because their preservation guarantees differ. `Yes (OPC)`
  marks features whose parts survive byte-for-byte when the legacy DOM would
  rewrite them. The document links `examples/compat.nim`, one executable file
  containing every documented example; `nimble example` runs it in CI.
- **Discarded alternative:** keep only generated API documentation (`docs/index.html`)
  and copy snippets into the README. That would not show preservation semantics
  and would let examples drift out of sync with the code. A documentation-only
  code block test was also considered but would duplicate the snippets.
- **Reason:** one executable example file is the smallest single source of truth
  and is already covered by all CI toolchains. The matrix is deliberately
  explicit about Phase 5–7 gaps so compatibility claims are auditable.

## 2026-11-28 — Phase 5.1a style and theme document

- **Decision:** `src/xlsx/styles.nim` uses `xmlio/spandom` to edit `xlsx/styles.xml`
  and the theme part in place. `cellXfs`, `cellStyleXfs`, named styles, `dxfs`,
  indexed colors and theme slots are read through small typed records; edits to
  named styles, raw `dxfs`, indexed colors and theme colors mark only the
  affected part dirty. Fragments parsed from another document are detached
  (raw spans cleared and nodes marked dirty) before insertion, because spans
  always refer to the source string of the DOM that parsed them.
- **Discarded alternative:** parse style and theme XML with `std/xmltree`,
  rebuild the whole part and save it. That would rewrite prefixes, attribute
  order, whitespace and unknown `<extLst>` subtrees, breaking the lossless
  guarantee. Keeping a single raw string per part would avoid corruption but
  would not provide typed access to styles.
- **Reason:** the span-based DOM already provides byte-identical serialization
  for untouched subtrees, and the OPC dirty tracking leaves every other part
  untouched. The split recorded in `docs/TODO.md` keeps typed format parsing
  (5.1b), rich strings (5.1c) and writer integration (5.1d) as separate tasks.

## 2026-11-29 — Phase 5.1b typed formats

- **Decision:** `xlsx/styles` now resolves `cellXfs` and `dxfs` to the existing
  `XlsxStyle` / `XlsxColor` types and exposes `internNumFmt`, `internFont`,
  `internFill`, `internBorder`, `addCellXf`, `updateCellXf`, `clearCellXf`,
  `addDxfStyle`, `updateDxfStyle` and `clearDxf`. Removing a record replaces it
  with a default one instead of shrinking the table, so ids used by cells and
  formatting rules remain valid. Serialization is shared with the streaming
  writer through new public `serializeFont`, `serializeFill`, `serializeBorder`,
  `serializeAlignment`, `serializeProtection` and `serializeNumFmt` helpers.
  Explicit false flags such as `<b val="0"/>` are preserved in both paths.
- **Discarded alternative:** renumber the tables after a removal, or rebuild
  `xlsx/styles.xml` from the format registry. Renumbering would silently retarget
  cells and conditional-formatting rules; rebuilding would drop unknown
  extensions and change unmodified subtrees.
- **Reason:** stable ids match how OOXML references style records, and sharing
  serializers keeps the editor and the new-file writer consistent. The full
  164-record `dxfs` round-trip over the conditional-formatting fixture verifies
  parity without introducing a dependency.

## 2026-12-01 — Phase 6.1 Agile encrypted OOXML reading

- **Decision:** Phase 6.1 uses `nimcrypto` (pure Nim, MIT) for Agile 4.4
  cryptographic primitives. A minimal in-tree CFB reader (`src/xlsx/cfb.nim`)
  and MS-OFFCRYPTO Agile decryptor (`src/xlsx/offcrypto.nim`) decrypt the
  `EncryptionInfo`/`EncryptedPackage` streams into a temporary decrypted ZIP.
  `password` is wired through `openPackage`, `openReader` and legacy `load`.
  Non-Agile MS-OFFCRYPTO versions are diagnosed with `XlsxCryptoFormatError`.
- **Discarded alternative:** shelling out to external tools or adding a C
  crypto/CFB dependency. That would complicate Windows/macOS builds and violate
  the core "no C bindings as a shortcut" rule.
- **Reason:** nimcrypto is already acceptable as a pure Nim dependency and the
  Agile 4.4 path covers modern Excel-encrypted files. CFB and decrypted-package
  size/chain limits reduce hostile-input risk.

## 2026-12-01 — Phase 6.2 sheet and workbook protection

- **Decision:** Sheet and workbook protection are represented as typed fields
  in legacy and streaming APIs, including modern hash attributes. Legacy save
  preserves unchanged protection DOM through snapshots. `src/xlsx/protection.nim`
  provides legacy XOR hashing/verification and modern SpreadsheetML hash
  generation/verification (SHA-512/SHA-384/SHA-256/SHA-1) using nimcrypto.
  Random salts use `nimcrypto/sysrand`.
- **Discarded alternative:** implement only opaque XML preservation. That would
  not satisfy the typed read/write API goal; helpers are still needed for users
  creating or verifying protected files.
- **Reason:** typed fields keep API parity with existing `XlsxSheetProtection`
  style while modern hash helpers make protection usable without exposing
  low-level crypto details. Known-vector tests pin the SHA-512 iteration format.

## 2026-12-01 — Phase 7.1 A1 reference rewriting

- **Decision:** Reference rewriting lives in `src/xlsx/formula/refs.nim` and works
  on text, building no workbook model. A single `XlsxRefEdit` descriptor
  (`axis`, `operation`, `at`, `count`) drives `rewriteFormula` (sheet-aware: it
  shifts unqualified references and references qualified with the named sheet,
  leaving other-sheet and external-workbook references alone) and
  `rewriteReference` (shifts every reference, for ranges known to belong to the
  edited sheet). Structural shifts move both relative and absolute `$`
  references; deleted targets become `#REF!`.
- **Discarded alternative:** a full formula parser/AST now. That is Phase 7.4;
  a token-aware scanner is enough to rewrite A1 references while preserving
  string literals, structured references, function names and quoted sheet names.
- **Reason:** Excel shifts absolute references on row/column insert/delete, so
  ignoring `$` avoids surprising users. Keeping the engine text-based makes it
  reusable for cell formulas and, later, for ranges stored in the worksheet DOM
  (7.1c) without touching the model.

## 2026-12-01 — Phase 7.1c DOM range rewriting

- **Decision:** On a structural edit, `insertRow`/`deleteRow`/`insertCol`/
  `deleteCol` also rewrite reference ranges in the parsed worksheet DOM
  (data-validation and conditional-formatting `sqref` plus `<formula>`,
  `<formula1>`, `<formula2>`) and in the workbook `<definedNames>` block for
  names scoped to the edited sheet. Shifts clamp at Excel's row/column limits so
  whole-column ranges such as `A:A` or `A1:A1048576` do not overflow.
  Hyperlink `ref` attributes are rebuilt from cells on save and need no rewrite.
- **Discarded alternative:** rewriting opaque part bytes (table parts, drawing
  anchors) by scanning their XML. Those parts are not parsed on the legacy path;
  scanning raw bytes risks corrupting unknown content, so they stay opaque.
- **Reason:** the DOM already round-trips unknown content losslessly, so touching
  only the known range attributes keeps edits safe and byte-stable elsewhere.

## 2026-12-01 — Phase 7.1d/e opaque part rewriting (tables, drawings)

- **Decision:** Structural edits also reach the `tableN.xml` and `drawingN.xml`
  parts through the sheet relationships. Table parts get `<table ref>`,
  `<autoFilter ref>` and `<sortState ref>` rewritten; drawing parts get
  `from`/`to` anchor `<row>`/`<col>` coordinates shifted. A drawing coordinate
  inside a deleted range collapses to the deletion point (anchors cannot
  vanish), and shifts clamp at Excel's limits. When nothing changes, the part's
  original raw bytes are restored so it stays byte-identical.
- **Discarded alternative:** scanning the raw part bytes with string search.
  Parsing with the existing DOM round-trips unknown content losslessly and
  avoids corrupting attribute ordering or text outside the ranges.
- **Reason:** the parts are now parsed only when an edit actually touches them,
  which keeps the lossless round-trip intact while completing reference
  rewriting for tables and images/charts anchored on the sheet.

## 2026-12-01 — Phase 7.2 modern-function prefixes

- **Decision:** `src/xlsx/formula/future.nim` holds the function tables taken from
  the MS-XLSX "future functions" list and the XlsxWriter documentation, split
  into `_xlfn.` future functions, `_xlfn.` dynamic-array functions and
  `_xlfn._xlws.` worksheet functions, plus `_xlpm.` LAMBDA parameters.
  `qualifyFormula` prefixes recognised calls via a token-aware scan (skipping
  string literals, quoted sheet names, structured references and already-prefixed
  names). It is applied to cell formulas in both writers and to
  data-validation/conditional-formatting formulas. The streaming option
  `qualifyFutureFunctions` defaults to on; the legacy path always qualifies.
- **Discarded alternative:** a full formula parser (Phase 7.4) to rewrite
  function names. A name scanner that only acts on `NAME(` is sufficient and
  keeps the writer constant-time.
- **Reason:** without the prefix Excel shows `#NAME?` for Excel 2010+ and
  dynamic-array functions. Defaulting the prefix on matches libxlsxwriter/
  xlsxwriter behaviour and needs no user action; the opt-out preserves exact
  text for callers who manage prefixes themselves.

## 2026-12-01 — Phase 7.3a CSE array-formula writing

- **Decision:** Legacy CSE array formulas are written as
  `<f t="array" ref="...">` via `arrayFormulaCell`/`textArrayFormulaCell`, with
  `arrayRef` validated as a plain `A1`/`A1:B2` range. The legacy path parses
  `t="array"` and `ref` into `XlsxCell.formulaIsArray`/`formulaRef` and emits them
  on save, and structural edits rewrite `formulaRef` with the reference engine.
- **Discarded alternative:** keep the writer's plain `<f>` and leave the legacy
  cell model unaware of array metadata. That silently dropped `t="array"`/`ref`
  on any unrelated edit, turning a working array formula into a normal formula.
- **Reason:** array formulas must remain arrays across edits and round-trips;
  preserving the attributes and rewriting the range keeps the file valid and
  matches what Excel and the licensed fixture produce.

## 2026-12-01 — Phase 7.3b dynamic arrays (`cm` + `metadata.xml`)

- **Decision:** A dynamic array is written as a legacy array formula
  (`<f t="array" ref="...">`) plus `cm="1"` on the cell, and the writer emits
  `xl/metadata.xml` with the `XLDAPR` metadata type and
  `xda:dynamicArrayProperties`, its `sheetMetadata` content type and workbook
  relationship. The exact bytes were taken from real jmcnamara/XlsxWriter output
  (`metadata.py`, `worksheet.py`) and cross-checked against rust_xlsxwriter
  (`src/metadata.rs`) and their `dynamic_array0*.xlsx` fixtures; the
  `xl/metadata.xml` body is pinned byte for byte in `tests/unit/tdynamicarray.nim`.
- **Discarded alternative:** invent the metadata part from the ECMA spec alone.
  The spec is ambiguous about the `cm` cell-metadata index and the exact
  `XLDAPR` attribute set; the reference files are the source of truth.
- **Reason:** without `cm="1"` and the metadata part Excel shows the formula as
  a legacy single-cell array instead of a spilled dynamic array.

## 2026-12-01 — Phase 7.5 `fullCalcOnLoad` write option

- **Decision:** The streaming writer emits
  `<calcPr calcId="124519" fullCalcOnLoad="1"/>` after `definedNames` by default;
  `XlsxWriteOptions.fullCalcOnLoad` turns it off. The literal matches the default
  output of jmcnamara/XlsxWriter and rust_xlsxwriter.
- **Discarded alternative:** always store cached results and never force a
  recalculation. The streaming writer stores only the caller-supplied cached
  values (often 0), so without `fullCalcOnLoad` third-party readers would show
  stale results.
- **Reason:** forcing recalculation keeps formula cells correct in Excel and
  matches the reference implementations; the option covers callers that do
  provide real cached values.

## 2026-12-01 — Phase 7.4 formula parser

- **Decision:** `src/xlsx/formula/parser.nim` provides `tokenizeFormula` and
  `parseFormula`. The tokenizer is a hand-written scanner (numbers, strings with
  `""` escapes, booleans, errors, A1/R1C1/3D/external/structured references,
  identifiers, operators, delimiters); the parser is a precedence-climbing
  expression parser producing an `XlsxFormulaNode` tree. Whitespace is treated as
  the range-intersection operator only between two references. Errors carry a
  source position. The parser is read-only analysis; it does not evaluate.
- **Discarded alternative:** a grammar-generator dependency or an evaluator in
  the core. The evaluator is the separate `xlsx_calc` package (7.6); a hand-written
  scanner keeps the zero-dependency core and is enough for reference analysis.
- **Reason:** correct reference analysis needs a real tokenizer (string and sheet
  handling, R1C1, structured references) that the earlier regex-style rewriting
  cannot provide. The corpus confirms the parser accepts every real formula used
  by the licensed fixtures.

## 2026-12-01 — Phase 7.6 evaluator as a separate package `xlsx_calc`

- **Decision:** The formula evaluator ships as a standalone package under
  `xlsx_calc/` with its own `xlsx_calc.nimble` that `requires "xl"`. It consumes the
  read-only `xlsx/formula/parser` AST and provides `values` (XlsxValue, error codes,
  coercions and operators), `eval` (`evaluate`/`evaluateFormula` with a core
  function set and a caller-supplied `XlsxCalcContext` for cells/ranges/names) and
  `deps` (reference collection, dependency graph, `topologicalOrder`, cycle
  detection). It is not imported by the `xl` core.
- **Discarded alternative:** embedding the evaluator in `xl`. Evaluation is a
  large, evolving surface (function library, array semantics) and must not grow
  the core's public API or dependencies; the plan keeps it separate.
- **Reason:** the parser and evaluator serve different users. A spreadsheet
  writer only needs parsing and reference analysis; only applications that must
  compute results in Nim need evaluation, so keeping it opt-in avoids coupling
  and keeps the core small.

## 2026-12-01 — Package layout: `srcDir` and the `xlsx_calc` subpackage

- **Decision:** `xlsx.nimble` sets `srcDir = "src"` and adds `xlsx_calc` to
  `skipDirs`. Before this, Nimble treated the package as a root-layout module
  (`entryPoints = xl.nim`) and **omitted the whole `src/` tree** on install, so
  every installed copy was broken (`import xl/formula/parser` and even
  `xl/legacy` could not resolve). The CI `linux-full` job also runs
  `xlsx_calc`'s own tests via a `working-directory: xlsx_calc` step.
- **Discarded alternative:** keeping the root `xl.nim` as the entry point and
  making `src/xlsx.nim` a duplicate. The root file is only a compatibility shim for
  root checkouts; the installed package must expose `src/xlsx.nim`.
- **Reason:** without `srcDir`, `nimble install` shipped 2 files instead of the
  31 that make up the library. With it, consumers and the `xlsx_calc` package
  resolve the real modules, and `xlsx_calc` is excluded from the `xl` package so it
  stays a separate dependency.

## 2026-12-03 — PLAN-V2 phase 0: defer moving legacy/xn out of src/

- **Decision:** Phase 0 does not move `legacy.nim`/`private/xn.nim` to
  `tests/oracle/legacy/`. The move happens in phase 1, together with the
  extraction of `core/`.
- **Discarded alternative:** move them now, as the plan's phase 0 step 4 says.
  That breaks the build: `styles.nim`, `typemap.nim`, `richtext.nim` and
  `writer/.nim` import `legacy` for its style/value types and have nothing to
  import until `core/` exists, so `nimble t1` would be red.
- **Reason:** the plan's own rule is "cada commit de fase deja `nimble t1`
  verde". Delaying the move by one phase keeps every commit green and still
  removes `legacy` from `src/` before phase 2 starts using the new editor.

## 2026-12-03 — PLAN-V2 phase 1: core types extracted; legacy move deferred again

- **Decision:** Phase 1 extracts the shared style/rich/error/ref types into
  `src/xlsx/core/` (`style.nim`, `errors.nim`, `refs.nim`). `styles.nim`,
  `typemap.nim`, `richtext.nim` and `writer/styles.nim` now import `core` instead
  of `legacy`; `legacy` imports and re-exports `core`, and its duplicate
  definitions are removed. `check-deps` drops from six exceptions to one
  (`src/xlsx.nim:legacy`).
- **Deferred:** moving `legacy.nim`/`private/xn.nim` to `tests/oracle/` (the
  phase's closing step).
- **Discarded alternative:** move them now and drop the `legacy` re-export from
  `src/xlsx.nim`. That is impossible while the v1 facade IS the legacy API: the 14
  examples and ~38 tests call `newWorkbook`, `workbook.add`, ... and would all
  break, so `nimble t1` would be red — against the plan's own rule.
- **Reason:** the last `src/xlsx.nim:legacy` exception can only disappear once the
  v2 facade exists (phase 3) and examples/tests migrate (phase 5). The oracle
  move belongs with those phases; the substantive phase-1 goal (shared core with
  no engine depending on legacy except the eventual facade) is met.

## 2026-12-03 — PLAN-V2 phase 3b: Value is a flat object; concrete converters

- **Decision:** `core/value.nim` defines `Value` as a plain object (fields
  `kind`, `number`, `text`, `boolean`) instead of a `case` variant, and its
  converters are concrete overloads (`int`, `int64`, `float`, `float32`,
  `string`, `bool`, `DateTime`) instead of the `SomeInteger`/`SomeFloat`
  typeclasses.
- **Discarded alternative:** a variant object with typeclass converters. That
  combination triggers a Nim codegen internal error (`getTypeDescAux(tyOr)`)
  when a `varargs[Value]` proc (such as `append`) is called more than once with
  converter arguments. Reproduced in a minimal case.
- **Reason:** the facade's ergonomics (`ws.append("Name", 42)`) rely on
  converters feeding `varargs`; the flat object plus concrete converters is the
  smallest change that keeps the API and compiles reliably. Phase 3b also fixes
  two serializer bugs surfaced by the corpus: prefixed `<x:sheetData>` parts and
  self-closing `<sheetData/>`.

## 2026-12-04 — v2 editor façade and the 2.0.0 migration

- **Decision:** ship the ergonomic editor as a new module tree
  (`xlsx/book/{model,sst,styletable,sheetxml,workbook,create,structure,features,styleappend,bookapi}.nim`)
  with **1-based** indices, an immutable `Value`/`Style`, and byte-for-byte
  preservation of untouched OPC parts. The v1 DOM editor (`xl/legacy`,
  `private/xn`) is retained through Phase 5 and deleted in Phase 6 (2.0.0); the
  last v1 release is tagged `v1-legacy-final`.
- **Discarded alternative:** retrofit the v2 ergonomics onto the existing DOM
  (`XlsxCell`/`XlsxSheet`) types, or ship a compatibility shim mapping v1 names onto
  v2. Both keep the DOM's whole-part rewrite and the 0-based legacy indices,
  which conflict with the lossless-locality and 1-based goals; a shim also
  freezes accidental v1 details we want to change.
- **Reason:** a clean façade over the OPC/streaming core lets the editor preserve
  unknown parts, append to an opened `styles.xml` instead of regenerating it, and
  expose Excel-like indices without disturbing the streaming reader/writer, which
  keep their v1 surface unchanged. `docs/MIGRATING.md` maps v1 calls to v2 so the
  removal is documented rather than silent.

## 2026-12-04 — legacy-semantics tests kept until Phase 6

- **Decision:** `trefdom`, `tprotection`, `tgolden` (+ `tests/golden/*`) and
  `tdifferential` keep exercising the legacy API until `xl/legacy` is removed.
  They pin behaviour (full-DOM range rewriting on edit, typed protection
  round-trip, whole-API golden snapshots, legacy-reader differentials) that the
  v2 façade does not yet reproduce; replacing them needs new v2 capabilities
  (opened-sheet DOM parsing, protection read-back, a v2 golden oracle).
- **Discarded alternative:** delete them now. The ratchet and Phase-5 rule are
  "migrate, not delete"; dropping the only coverage of those behaviours would
  lose regression protection.
- **Reason:** they remain valid tests of code that still ships in 2.0.0 until
  Phase 6; `docs/PROGRESS-V2.md` records why each is deferred.
