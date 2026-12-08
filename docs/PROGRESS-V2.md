# PLAN-V2 progress

One checkbox per phase/block. Record the last `t1`/`t2` result (date + commit)
after each gate.

## Phases

- [x] **Phase 0 — preparation** (see notes below)
- [~] Phase 1 — shared `core` types: extracted to `src/xlsx/core/{style,errors,refs}.nim`;
      dependents import `core`, not `legacy`. Oracle move deferred to phases 3+5
      (see DECISIONS).
- [~] Phase 2 — editor engine (`book/`):
      **2a done** — sparse model (`book/model`), shared strings (`book/sst`),
      style table (`book/styletable`).
      **2b done** — `book/sheetxml`: split a worksheet at `<sheetData>` (prefix
      and suffix preserved verbatim), parse cells into the model, and re-serialize
      (integral numbers as `1`, ints; array/dynamic `cm=` attributes). Documented
      limitation: a rewritten sheet loses cosmetic attributes like `<row spans>`;
      untouched sheets stay byte-identical via OPC dirty tracking. Tests:
      `tests/unit/tbookmodel.nim`, `tests/unit/tbooksheetxml.nim` (including a
      whole-corpus parse→serialize→parse model round-trip).
      **2c done** — `book/workbook`: open (lazy sheet load via workbook
      relationships) + save with dirty tracking. `tests/integration/tbookidentity.nim`
      proves both milestones: open→save keeps every part byte-identical over the
      whole corpus (25 fixtures), and editing one sheet rewrites only that part.
      Phase 2 core is complete; the ergonomic API on top lands in phase 3.
- [~] Phase 3 — ergonomic facade: **3a done** — `core/value` (`Value` +
      conversions) and `book/bookapi` (`Workbook/Sheet/Cell/Range`, 1-based
      indexing, A1 refs, `newWorkbook`, `openWorkbook`, read/write cells and
      ranges, `save`, `close`). `newWorkbook` writes a minimal package via
      `book/create`. Tests: `tests/unit/tbookapi.nim`, `tests/contract/tapi_sketch.nim`.
      **3b done** — `append`, `merge`, `freeze`, `col().width`, with
      schema-ordered injection of `<sheetViews>`, `<cols>` and `<mergeCells>`
      into the preserved frame. Tests: `tests/unit/tbookapi3b.nim`.
      Deferred: multi-sheet creation (needs OPC add-part) and `style()`/`+`.
      **3c done** — `book/objects` (`writeObjects`/`readObjects` over object or
      tuple fields, `Option[T]` support) and `stream/api` (`streamWriter`,
      `StreamSheet.append`, `streamRows`, `StreamRow.cellValue`). Tests:
      `tests/unit/tbookobjects.nim`; `tapi_sketch` extended.
      Phase 3 facade complete (multi-sheet creation and `style()`/`+` remain
      later increments).
- [x] Phase 4 — functional parity (blocks 1–7): `style()` +
      `+` builders, `Cell`/`Range` `style=`, styles serialized to `styles.xml`
      for created workbooks; styled-but-empty cells keep their `s=`. Opened-file
      styling (preserving the original `styles.xml`) is deferred to a later
      block. Tests: `tests/unit/tbookstyles.nim`.
      **block 2 (formulas) done** — `Cell`/`Range` `formula=`, `formula(cell)`,
      `arrayFormula(cell, f, ref)`, `dynamicFormula(cell, f, ref)` and a
      `formula"..."` literal; formulas are `_xlfn.`-qualified automatically and
      dates get a built-in date number format. Tests:
      `tests/unit/tbookformulas.nim`.
      **block 3 (sheet structure) done** — `<dimension>`, row height/hidden/
      outline (`row(n).height=`, `.hidden=`, `.outlineLevel=`) and column
      hidden/outline (width already). Option-only rows are emitted. Tests:
      `tests/unit/tbookstructure.nim`.
      **block 4 (structural edits) done** — `insertRows`/`deleteRows`/
      `insertCols`/`deleteCols` shift cells, rewrite formulas via
      `xlsx/formula/refs` (`#REF!` for deleted targets) and move merges, frozen
      panes, column formats and row options. Tests: `tests/unit/tbookedit.nim`.
      **block 5a (validation + conditional formatting) done** — `book/features.nim`
      holds the types and schema-ordered serializers: `addValidation` with
      `listValidation`/`listValidationRange`/`numberValidation`, and
      `conditionalFormat` with `cellIsRule`/`expressionRule`/`colorScaleRule`/
      `dataBarRule`/`iconSetRule` (formulas `_xlfn.`-qualified). Tests:
      `tests/unit/tbookvalidation.nim`, `tests/unit/tbookcf.nim`.
      **block 5b-1 (tables + OPC add-part) done** — OPC gains
      `addPart`/`addRelationship`/relaxed `markDirty` (new parts, content-type
      overrides preserving PartName case, new `.rels`); `addTable` writes
      `tableN.xml`, the sheet relationship, the content-type override and
      `<tableParts>` on save. Tests: `tests/unit/tbooktables.nim`.
      **block 5b-2 (comments + images) done** — `addComment` writes a
      `commentsN.xml` part, a `vmlDrawingN.vml` note shape and `<legacyDrawing>`
      plus the sheet relationships/content types; `addImage` writes
      `xl/media/imageN.ext`, a `drawingN.xml` with a one-cell anchor (EMU extents
      from the header at 96 DPI or explicit), the drawing rels and `<drawing>`.
      Tests: `tests/unit/tbookcomments.nim`.
      **block 6 (document properties + protection) done** — `setTitle`/
      `setCreator`/`setProperties`/`addCustomProperty` write
      `docProps/core.xml`, `app.xml` and `custom.xml`; `protectSheet`/
      `unprotectSheet` (legacy XOR hash via `xlsx/protection`) write
      `<sheetProtection>`, and `protectWorkbook` writes `<workbookProtection>`
      into `xl/workbook.xml`. Tests: `tests/unit/tbookdocprops.nim`.
      **block 7 (containers + preserve-only) done** — `newWorkbook(kind=...)`
      selects `.xlsx`/`.xlsm`/`.xltx`/`.xltm` (workbook main content type);
      encrypted reading already flows through `openWorkbook(path, password)`
      (`tests/unit/tencrypted.nim`); unknown parts (VBA, pivots, ...) are copied
      byte for byte by OPC. Tests: `tests/unit/tbookcontainers.nim`.
      **Phase 4 complete (blocks 1–7).**
      **Deferred items done** — `addSheet` creates sheet parts/relationships/
      sheetIds/content types (multi-sheet), and styling an *opened* file appends
      new records into the original `styles.xml` (via `book/styleappend`) while
      preserving existing bytes; `readPart` now returns unsaved edits. Fixed the
      created-workbook style id (registry id is the `cellXfs` index). Tests:
      `tests/unit/tbookdeferred.nim`.
- [x] Phase 5 — migrate tests, examples, CLI and docs
- [x] Phase 6 — delete `legacy`
- [x] Phase 7 — rebuild CI

## Phase 0 checklist

- [x] Tag `v1-legacy-final` on the last legacy commit.
- [x] Disable CI (`.github/workflows/test.yml` → `workflow_dispatch` only).
- [x] Local test infra: `nimble t0|t1|t2|tsan`, `tools/check-deps.sh`,
      `tools/ratchet.sh`, `.githooks/pre-push` (install with
      `git config core.hooksPath .githooks`).
- [x] Baseline `.ratchet` (56 files, 2044 `doAssert`).
- [ ] Move `legacy.nim` + `private/xn.nim` out of `src/` — **deferred to phase 1**
      (see `DECISIONS.md`: moving them now breaks `styles/typemap/richtext/
      writer`, which still need their types until phase 1 extracts `core`).
- [ ] Capture legacy goldens (`tests/golden/`).
- [x] `docs/API-V2.md` (frozen target API).
- [ ] `tests/contract/tapi_sketch.nim` compiling (kept out of `t1` until phase 3).

## Gate log

| Date | Commit | t0 | t1 | t2 | Notes |
|------|--------|----|----|----|-------|
| 2026-12-03 | phase 0 | ok | ok | – | goldens basic/edit generated; legacy move deferred to phase 1 |
| 2026-12-03 | phase 1 | ok | ok | – | core/{style,errors,refs} extracted; 1 dependency exception left (src/xlsx.nim) |
| 2026-12-03 | phase 2a | ok | ok | – | book/{model,sst,styletable} + tbookmodel; no src/ import of book yet |
| 2026-12-03 | phase 2b | ok | ok | – | book/sheetxml (split+parse+serialize) + tbooksheetxml; corpus model round-trip |
| 2026-12-03 | phase 2c | ok | ok | – | book/workbook + tbookidentity: 25 fixtures byte-identical; locality verified. Phase 2 core complete |
| 2026-12-03 | phase 3a | ok | ok | – | core/value + book/bookapi (create/open/read/write/range/save); tbookapi + tapi_sketch pass |
| 2026-12-03 | phase 3b | ok | ok | – | append/merge/freeze/col width with schema-ordered injection; Value flattened; tbookapi3b |
| 2026-12-03 | phase 3c | ok | ok | – | writeObjects/readObjects + streaming facade; tbookobjects |
| 2026-12-03 | phase 4·1 | ok | ok | – | styles builder + styles.xml for created workbooks; tbookstyles |
| 2026-12-03 | phase 4·2 | ok | ok | – | formulas (plain/array/dynamic, _xlfn, dates); tbookformulas |
| 2026-12-03 | phase 4·3 | ok | ok | – | dimension, row/col height/hidden/outline; tbookstructure |
| 2026-12-03 | phase 4·4 | ok | ok | – | insert/delete rows and cols with formula rewriting; tbookedit |
| 2026-12-03 | phase 4·5a | ok | ok | – | data validation + conditional formatting; tbookvalidation, tbookcf |
| 2026-12-03 | phase 4·5b-1 | ok | ok | – | OPC add-part + worksheet tables; tbooktables |
| 2026-12-03 | phase 4·5b-2 | ok | ok | – | comments (notes+VML) and one-cell-anchor images; tbookcomments |
| 2026-12-03 | phase 4·6 | ok | ok | – | doc properties (core/app/custom) + sheet/workbook protection; tbookdocprops |
| 2026-12-03 | phase 4·7 | ok | ok | – | container kinds (.xlsm/.xltx/.xltm) + preserve-only; tbookcontainers |
| 2026-12-03 | phase 4·deferred | ok | ok | – | multi-sheet addSheet + opened-file style append; tbookdeferred |
| 2026-12-04 | phase 5·prot | ok | ok | – | migrate tprotection (v2 write + streaming read); full-protection overloads |
| 2026-12-04 | phase 5·merge | ok | ok | – | parse+move merges on opened sheets; tbookedit |
| 2026-12-04 | phase 5·refdom | ok | ok | – | structural edits rewrite validation/CF/table/drawing/defined-name ranges; trefdom |
| 2026-12-04 | phase 5·golden | ok | ok | – | v2 golden contract + regenerated snapshots; tgolden |
| 2026-12-04 | phase 5·differential | ok | ok | – | v2 reader differential: 2980 cells, no gaps; tdifferential |
| 2026-12-04 | fix | ok | ok | – | rich-text/namespaced shared strings, t="d" ISO dates |

## Phase 5 migration status (legacy → v2)

Migrated tests now drive the v2 facade (`openWorkbook`/`wb[i]`/`save`) instead of
`xl.load`/`XlsxCell`: tpreserve, tcomments, ttables, tdocprops, tsparklines,
tcharts, timages, tconditionalFormatting, tdataValidations, tdefinednames,
tpagesetup, tprintareas, thiddenoutline, tstreamingwriter, tschemaorder,
tencrypted, trefrewrite, tfuturewriter, tarrayformula, tdates, tformatregistry,
tsrc. Streaming-only tests (tviews, ttypemap, tautofilter, tparity) only narrow
their imports.

Still legacy-semantics; each needs a new v2 capability before it can move (they
stay green now because `src/xl` still re-exports legacy until Phase 6):

- `tgolden` / `tests/golden/*` — golden snapshots of the whole v1 API; needs a
  v2 golden scenario set (basic + edit) before it can replace the legacy oracle.
- `tdifferential` — legacy-reader differential vs reference JSON; superseded by
  `tdifferential_stream` once legacy is removed.

Bugs fixed while migrating: self-closing `<sheetData/>`; prefix-aware
`<x:sheet>`/`<x:row>`/`<x:col>` parsing; `t="str"` formula-result cells;
property-preserving `core.xml` edits; Excel 1900 leap-year correction in
`asDateTime`; `cellXfs` style index (no base shift).

## Phase 6 — remove the legacy editor (2.0.0)

- Deleted `src/xlsx/legacy.nim` and `src/xlsx/private/xn.nim`; `src/xlsx.nim` now
  re-exports `xlsx/book/bookapi` (the v2 façade) instead of legacy.
- Version bumped to 2.0.0.
- `tools/check-deps.sh`: no legacy exceptions remain.
- Added `Sheet.copy(name)` (v2) so `timages`' copy-preservation tests run on the
  v2 editor.
- Fixed a real OPC bug: `.rels` targets are now serialized relative to the source
  part (`../tables/...`), instead of the resolved absolute name that corrupted
  relationships whenever an existing package was rewritten.
- `nimble docs` now documents the v2 API under `docs/xl/book/` (no separate
  `bookapi.html` step).

Every test, example (`nimble example`), golden scenario and the docs build pass
without `legacy.nim`.

## Phase 7 — CI restored

- `.github/workflows/test.yml` runs on push/PR to `main`:
  `linux-full` (Nim 2.0.16 + 2.2.14: check-deps + ratchet, `nimble test`,
  `nimble golden`, `xlsx_calc` tests, `nimble example`), `windows-compat`
  (`nimble testCompat`), `differentials` (differential + parallel read) and
  `sanitizers` (ASan/UBSan).
- **macOS runs on demand only** (`workflow_dispatch` with `run_macos`), never on
  push/PR. Benchmarks also run only on demand (`run_bench`).
- Benchmarks migrated to the v2 editor so they compile under 2.0.0.
- Fixed CI portability: `check-deps`/`ratchet` are invoked with `bash` (they use
  bash arrays and `[[ ]]`; Ubuntu's `sh` is dash), and a Nim 2.0.16 iterator
  capture in `tbooksheetxml` was hoisted to a top-level `func`.

All jobs green on GitHub (Nim 2.0.16 and 2.2.14).
