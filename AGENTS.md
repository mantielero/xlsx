# AGENTS.md — Evolving `xlsx` (Nim) towards parity with calamine / rust_xlsxwriter / umya / OpenXLSX / xlsxio

This document is the working guide for the agent that executes the plan. Read it in full before touching any code and consult it at the start of every phase.

## 1. Goal

Extend `xlsx` (a pure Nim library to read, create and modify `.xlsx`/`.xltx` files; dependencies: `zippy`, `nimcrypto`) to cover, in Nim and without mandatory C bindings:

1. **Streaming reads** of large files with bounded memory (calamine / xlsxio level).
2. **Constant-memory streaming writes** (rust_xlsxwriter / libxlsxwriter level).
3. **Lossless editing** of existing files (open → modify → save without breaking what is not understood).
4. **Rich functionality**: full styles, panes, validation, conditional formatting, tables, images, charts (preserve first, create later).
5. **Formulas**: correct reading/writing; evaluator only as a separate package.

### 1.1 Public API

- The 2.0.0 public API is the v2 editor façade (`xlsx/book/bookapi`).
- The library lives in `src/` with the public API in `src/xlsx.nim` (Nimble `srcDir = "src"`). Tests, examples and benchmarks import it as `xlsx` (see the per-directory `config.nims`).
- Benchmarks and parity tests compare `src/` against `tests/contract/` (golden tests) and against Excel-authored fixtures in `tests/fixtures/`.
- The public API is a compatibility contract (rule of section 2): `tests/contract/tgolden.nim` pins it (behavioural *golden tests*).

## 2. Agent rules (mandatory)

- **Language:** all code, identifiers, comments, test names, commit messages and new documentation must be in English. Existing files written in Spanish are not rewritten unless explicitly requested.
- **Assume nothing about the current state of `xlsx`.** If the code contradicts this document, the code wins; record the discrepancy in `docs/AUDIT.md`.
- **Work in phases and small tasks.** One task = one commit with tests. Do not start a phase until the previous one meets its exit criterion (section 8).
- **Continuous testing.** After every change run `nimble test`. Never leave the tree red at the end of a task.
- **API compatibility.** Do not break the existing public API without adding an alias or a deprecation (`{.deprecated: "use X".}`) and a note in `CHANGELOG.md`.
- **Lossless by default.** Whatever is not understood is preserved byte for byte. Losing user data is the worst possible failure.
- **No new dependencies without justification** in `docs/DECISIONS.md`. Optional dependencies go behind a `-d:` flag.
- **Security from the start** (section 7): every input file is hostile.
- **Do not invent Nim or zippy APIs.** Check the source code or the installed documentation before using them. If in doubt, write a minimal test that proves it.
- **Do not claim performance without measuring.** Every "performance" change comes with a before/after benchmark in `bench/`.
- If a task is much bigger than estimated, **stop and split it** in `docs/TODO.md` instead of delivering something half-done.

## 3. Target repository structure

```
xlsx.nimble                   # package definition (srcDir = "src")
src/
  xl.nim                      # public entry point; re-exports the public API
  xl/
    book/                     # v2 editor façade: model, sst, styletable, sheetxml,
                              # workbook, create, structure, features, styleappend, bookapi
    zipio.nim zipdeflate.nim zipwriter.nim   # ZIP reading/writing (streaming, ZIP64)
    opc.nim                   # [Content_Types], .rels, parts, dirty tracking
    xmlio/
      tokenizer.nim           # DOM-free pull tokenizer (critical path)
      spandom.nim             # span-based DOM for small parts
    private/
      fastfloat.nim           # number parsing
    reader/
      stream.nim reader.nim   # streaming reader + metadata passes
      parallel.nim            # per-sheet parallel reads
    writer/
      stream.nim writer.nim   # streaming writer
      styles.nim limits.nim numbers.nim   # format registry, limits, float formatting
    features/
      imagedims.nim           # image header dimensions
    formula/
      refs.nim                # A1 reference rewriting for structural edits (7.1)
      future.nim              # _xlfn./_xlws./_xlpm. tables and qualification (7.2)
    util/
      autofit.nim             # column/row autofit
    styles.nim richtext.nim typemap.nim protection.nim   # styles doc, rich text, typed mapping, hash helpers
    cfb.nim offcrypto.nim     # MS-OFFCRYPTO Agile encrypted reading (6.1)
tests/
  unit/  integration/  contract/  dates/  fixtures/
bench/                        # reproducible benchmarks + comparison scripts
docs/
  AUDIT.md  DECISIONS.md  COMPAT.md  TODO.md
tools/
  xlsx_cli.nim xmlcmp.nim       # CLI (info/dump/to-csv/diff/validate) and XML parity harness
```

This tree reflects the 2.0.0 layout: the v2 editor lives in `xlsx/book/`, the v1 DOM editor (`legacy.nim`, `private/xn.nim`) was removed, and `src/xlsx.nim` re-exports the v2 API.

Move the existing code into this structure gradually (with re-exports), not all at once.

## 4. Reference commands

Adjust if the project already defines others; document any change in `docs/DECISIONS.md`.

```bash
nimble test                                      # unit and integration tests
nimble testCompat                                # OS-compatibility smoke suite (Windows/macOS CI)
nim c -r --mm:orc tests/unit/txmlio.nim          # one suite (e.g. tokenizer/DOM)
nim c -d:release --mm:orc --threads:on bench/nim/bench_read_xl.nim
nim c -d:danger --mm:orc --threads:on bench/nim/bench_read_xl.nim   # final measurement
```

Also compile the tests with `--mm:orc` and with `-d:useMalloc` + sanitizers (`--passC:-fsanitize=address,undefined --passL:-fsanitize=address,undefined`) in the security CI job.

## 5. XML decision (already made; do not reopen without data)

Do not depend on a generic XML library on the critical path.

1. **Critical path** (`sheetN.xml`, `sharedStrings.xml`): own pull tokenizer in `xmlio/tokenizer.nim`.
   - Operates on a buffer (`ptr char` + `len`) and emits events as slices (start, length), without creating a `string` per event.
   - Decodes entities only if the slice contains `&` (fast path with `memchr`). Supports `&amp; &lt; &gt; &quot; &apos;`, `&#N;`, `&#xH;` and the OOXML `_xHHHH_` escapes in strings.
   - Resolves namespace prefixes once at the root and compares by local name (some generators use `x:row`). Supports **OOXML Strict** (different namespace URIs, e.g. `http://purl.oclc.org/ooxml/spreadsheetml/main`).
   - Handles UTF-8 BOM, `xml:space="preserve"`, CDATA, comments and PIs (ignored). Input is UTF-8; UTF-16 is rejected with a clear error.
   - Incremental input API (chunks with carry-over) to support streaming inflate.
2. **Small editable parts** (`workbook.xml`, `styles.xml`, `.rels`, `[Content_Types].xml`, drawings): `xmlio/spandom.nim`, a DOM where each node stores indices into the original buffer; unmodified subtrees are re-serialised as raw bytes. As an initial bridge, `std/xmltree` or the `smelly` library (guzba) may be used, noting it in `DECISIONS.md`.
3. **Writing**: no library. Pre-allocated `string` buffers + an escape function with a fast path (if there are no special characters, a single `add`).

**Decision gate (Phase 1, task 1.4):** benchmark the own tokenizer against `std/parsexml` and `smelly` on a `sheet.xml` with ≥1M rows. Record the results in `DECISIONS.md`. If the own tokenizer is not clearly faster than `smelly` for the small-parts DOM, use `smelly` there and reserve the tokenizer for streaming.

## 6. Phases and tasks

Each task states its deliverable and verification. Mark it with `[x]` in this file when done.

### Phase 0 — Foundations (do not add functionality yet)

- [x] **0.1 Audit.** Read all the code in `upstream/xl/` (sources, tests, examples and README). Produce `docs/AUDIT.md` with a *feature × (read / write / preserve on save)* matrix for: styles, rich strings, formulas, hyperlinks, merged cells, insert/delete rows and columns (does it adjust formulas, merges, names, validations?), freeze panes, autofilter, validation, conditional formatting, tables, images, charts, comments, defined names, macros, document properties. Include how it uses `zippy` (does it load the whole ZIP? does it inflate to a `string`?) and how it parses XML (`std/xmlparser`?). *Verification:* every row cites file and function.
- [x] **0.2 Test corpus.** `tests/fixtures/`: real files from the test repositories of calamine, openpyxl, libxlsxwriter/rust_xlsxwriter, Apache POI and ClosedXML. **Check the license of each fixture** and document it in `tests/fixtures/LICENSES.md`; exclude anything that cannot be redistributed and describe it in a download script. Include cases: different namespace prefixes, Strict OOXML, hidden sheets, empty/mixed cells, sharedStrings with rich text, 1904, dates, errors, shared formulas, arrays.
- [x] **0.3 XML parity harness.** A utility that compares two XML documents element by element, ignoring attribute order and whitespace. It is the basis of the method: generate the same file with `xl` and compare it with one created by Excel (as libxlsxwriter and rust_xlsxwriter do).
- [x] **0.4 Differential read tests.** A script that reads each fixture with `xl` and with calamine/openpyxl (in a separate environment) and compares cell values. The reference data can be precomputed and stored as JSON.
- [x] **0.5 Baseline benchmarks.** `bench/`: datasets at 10k/100k and 1M rows × 10 columns (numbers at 1M; strings and dates at 10k/100k). Measure baseline `xl` against calamine, xlsxio, libxlsxwriter, rust_xlsxwriter and OpenXLSX: time, peak RAM and output size. Results in `bench/RESULTS.md`; the level strategy is recorded in `docs/DECISIONS.md`.
- [x] **0.6 CI.** Full test battery on Linux with Nim 2.0.16 and 2.2.14, plus AddressSanitizer/UndefinedBehaviorSanitizer. Windows runs an OS-compatibility smoke suite (`nimble testCompat`) on Nim 2.0.16 and 2.2.14. macOS compat smoke (`nimble testCompat`, Nim 2.0.16 and 2.2.14) runs on demand via `workflow_dispatch` input `run_macos` due to runner cost/instability. Nimble package cache is enabled to reduce CI time. Policy history is recorded in `docs/DECISIONS.md`.
- [x] **0.7 Freeze the contract.** Record the baseline commit in `upstream/BASELINE.md` (the fork is at the repository root, not in `upstream/xl/`). Turn the baseline examples and date test into executable behavioural tests against the current library (`tests/contract/tgolden.nim`).

**Phase 0 exit:** `AUDIT.md`, corpus, harness and baseline benchmarks committed.

### Phase 1 — ZIP, OPC and lossless round-trip

- [x] **1.1 ZIP layer.** `zipio`: open via mmap or bounded reads; central directory; **ZIP64**; *stored* and *deflate* entries; data descriptors (bit 3). If `zippy` does not offer incremental inflate, implement **streaming inflate** (32 KB window) or propose an API to zippy; document the decision. Fast CRC32 (slicing-by-8).
- [x] **1.2 OPC layer.** Parts, `[Content_Types].xml`, relationships, relative path resolution. All unknown parts are stored as raw bytes.
- [x] **1.3 Dirty tracking.** Only modified parts are re-serialised; the rest is copied as is (without recompressing, if possible).
- [x] **1.4 Tokenizer and spandom.** As per section 5, with exhaustive unit tests for entities, namespaces, Strict, BOM and chunk boundaries (the tokenizer must give the same result when the input is split into 1-byte, 7-byte, 4 KB… chunks). Includes the benchmark decision gate.
- [x] **1.5 Migrate the code from `upstream/xl/` to `src/`** on top of the new core without changing the public API; the golden tests from 0.7 must pass.
- [x] **1.6 Round-trip.** Test: open → save without changes for every fixture → unmodified parts are byte-identical; open → modify one cell → only the affected parts change.

**Exit:** lossless round-trip of the whole corpus; basic fuzzing of the tokenizer with no crashes.

### Phase 2 — Streaming reader

- [x] **2.1 Row iterator** (`for row in sheet.rows`) with typed cells: `s`, `str`, `inlineStr`, `b`, `e`, `d`, `n`; empty cells and gaps.
- [x] **2.2 SharedStrings in three modes:** in memory, lazy offset index, and mmap. Selected by option.
- [x] **2.3 Dates.** Detect date cells by `numFmtId` (built-in 14–22 and 45–47) and analysis of custom formats; 1900 and 1904 support; conversion to Nim `DateTime`/`Time` without time-zone ambiguity.
- [x] **2.4 Formulas.** Read formula text, cached value, shared formulas (`t="shared"`, expanded with relative reference translation) and array formulas (`t="array"`).
- [x] **2.5 Sheet metadata:** merged cells, hidden sheets, hidden rows/columns, defined names, dimension.
- [x] **2.6 Fast number parsing.** Measure `parseFloat` against an Eisel-Lemire implementation; adopt the better one with an equivalence test against `strtod` over ≥1M random values.
- [x] **2.7 Parallel per-sheet reading** (`--threads:on`, no shared mutable state).
- [x] **2.8 Differentials.** All fixtures match calamine/openpyxl.

**Exit:** reading 1M × 10 with bounded RAM (goal: peak independent of the number of rows, except for the in-memory sharedStrings mode) and time in the same order as calamine. If not reached, document the gap and the reason in `bench/RESULTS.md`.

### Phase 3 — Constant-memory writer

- [x] **3.1 Format registry** with deduplication (font, fill, border, alignment, protection, numFmt) and `styles.xml` flushed on close.
- [x] **3.2 Streaming writer.** Ascending rows written directly to the ZIP entry. Strings via `inlineStr` (constant mode) or sharedStrings in a temporary file (normal mode).
- [x] **3.3 Schema element order.** Elements before `sheetData` (sheetViews, cols, sheetFormatPr) are fixed before the first row. Elements after it (mergeCells, autoFilter, conditionalFormatting, dataValidations, hyperlinks, pageSetup, drawing, tableParts) are buffered and emitted on close. Respect the ECMA-376 schema order.
- [x] **3.4 Excel limit validation:** 1,048,576 rows × 16,384 columns, 32,767 characters per cell, sheet names ≤31 characters without `[]:*?/\`, no duplicates (case-insensitive).
- [x] **3.5 Numbers.** *Shortest round-trip* float formatting and fast integers; integers >2^53 with an option to write them as strings.
- [x] **3.6 Parity.** For every feature written, an XML parity test against a reference file created in Excel (harness 0.3).
- [x] **3.7 Parallel block compression** (optional, only if the benchmark justifies it).

**Exit:** write 1M × 10 with constant memory; the file opens without repairs in LibreOffice (automatic verification in CI) and passes XML parity.

### Phase 4 — Nim ergonomics

- [x] **4.1 Type mapping:** `toSheet[T](seq[T])` and `fromSheet[T](sheet)` for `object`/tuples via macros, with the pragma `{.xlColumn: "Name".}`; `Option[T]` for empty cells; `DateTime`/`Time`.
- [x] **4.2 Autofit** without loading fonts: embedded character-width tables (Calibri 11 by default, Arial) and the specification's column-width formula; CJK characters at double width; line breaks for row height.
- [x] **4.3 `xl` CLI:** `info`, `dump`, `to-csv`, `diff`, `validate`.
- [x] **4.4 Documentation:** `docs/COMPAT.md` with the final feature matrix and executable examples.

### Phase 5 — Sheet functionality (ordered by value/cost)

For each item: read, write and **preserve on edit**; round-trip and XML parity tests.
Large items are split into committable sub-tasks in `docs/TODO.md`; an item is
marked done only when all of its sub-tasks are merged.

- [x] **5.1 Full styles:** `cellXfs`, `dxfs`, named styles, theme and indexed colors, rich strings.
- [x] **5.2 View and page:** freeze and split panes, autofilter with filtered columns, hidden rows/columns, outline/grouping, page setup, headers/footers, print areas and titles.
- [x] **5.3 Rules:** data validation (list, range, numeric, date, custom), conditional formatting (`cellIs`, expression, `colorScale`, `dataBar`, `iconSet`; x14 extensions are **preserved**), defined names.
- [x] **5.4 Tables** (`tableN.xml`), including structured references.
- [x] **5.5 Comments:** legacy notes (comments + VML). Threaded comments: preserve only.
- [x] **5.6 Images:** `drawingN.xml` with oneCell/twoCell/absolute anchors; dimensions read from the PNG/JPEG/GIF/BMP header.
- [x] **5.7 Charts:** **first preserve them on edit**; afterwards, create bar/column, line, pie and scatter charts.
- [x] **5.8 Preserve only:** pivot tables, slicers, form controls, embedded objects, external links, `vbaProject.bin` (`.xlsm`) with its relationships and content types.
- [x] **5.9 Document properties:** `core.xml`, `app.xml`, `custom.xml`.
- [x] **5.10 Sparklines** (x14 extension): lossless preservation, typed streaming
  reading and typed writing with XML parity.

### Phase 6 — Advanced security and encryption

- [x] **6.1 Reading password-encrypted files** (MS-OFFCRYPTO: CFB container + agile AES encryption). `nimcrypto` is the pure Nim dependency; Agile 4.4 packages can be read via `openPackage`/`openReader`/`load` with `password`. Non-Agile MS-OFFCRYPTO versions fail with a clear diagnosed `XlsxCryptoFormatError`. Standard/CryptoAPI decryption is not implemented.
- [x] **6.2 Sheet and workbook protection** (legacy hash and SHA-512). Typed sheet/workbook protection in the legacy and streaming APIs covers legacy passwords and modern hash attributes (`algorithmName`, `hashValue`, `saltValue`, `spinCount`). `xl/protection.nim` provides legacy XOR and modern SHA-512/SHA-384/SHA-256/SHA-1 hash generation/verification. Full UI/workflow protection semantics remain Excel-defined.

### Phase 7 — Formulas

- [x] **7.1 Reference rewriting.** Inserting/deleting rows and columns rewrites: cell formulas, merged cells (moved with cells), defined names, conditional-formatting and validation ranges, table `ref`/`autoFilter`/`sortState` ranges, hyperlinks (rebuilt from cells) and drawing `from`/`to` anchors. `xl/formula/refs.nim` provides the engine; legacy insert/delete rewires formulas and worksheet/workbook DOM, restores untouched table/drawing parts byte-identically, clamps shifts at Excel's limits and turns deleted cell targets into `#REF!`. Edge cases (split/collapsed ranges, absolute/relative references, external and other-sheet references) are tested in `tests/unit/trefs.nim`, `tests/unit/trefrewrite.nim` and `tests/unit/trefdom.nim`.
- [x] **7.2 Modern-function prefixes** when writing (`_xlfn.`, `_xlfn._xlws.`, `_xlpm.`) with a table maintained in a single file; without them Excel shows `#NAME?`. `xl/formula/future.nim` holds the tables and `qualifyFormula`/`qualifyLambdaParameters`; both writers and the validation/conditional-formatting serializers apply them (streaming option `qualifyFutureFunctions`, default on). Tests in `tests/unit/tfuture.nim` and `tests/unit/tfuturewriter.nim`.
- [x] **7.3 Array formulas and dynamic arrays** (`t="array"`, `cm` attribute, `metadata.xml`). 7.3a writes legacy CSE array formulas (`arrayFormulaCell`, `t="array" ref="..."`), preserves them across legacy edits and rewrites their range on structural edits (`tests/unit/tarrayformula.nim`); 7.3b writes dynamic arrays (`dynamicArrayCell`, `cm="1"` plus an `xl/metadata.xml` part, content type and `sheetMetadata` relationship) matching XlsxWriter/rust_xlsxwriter, pinned byte for byte in `tests/unit/tdynamicarray.nim`.
- [x] **7.4 Formula parser:** tokenizer + AST for A1, R1C1, 3D and structured references. `xl/formula/parser.nim` provides `tokenizeFormula`/`parseFormula` with Excel operator precedence and positioned errors; every formula in the licensed corpus parses. Tests in `tests/unit/tformulaparser.nim`.
- [x] **7.5 `fullCalcOnLoad`** as a write option. `XlsxWriteOptions.fullCalcOnLoad` (default on) emits `<calcPr calcId="124519" fullCalcOnLoad="1"/>` after `definedNames`, matching XlsxWriter; tests in `tests/unit/tfullcalc.nim`.
- [x] **7.6 Evaluator as a separate package `xl_calc`** (dependency graph + core functions). Delivered as a standalone package in `xl_calc/` (its own `xl_calc.nimble`) that depends on `xl` and uses `xl/formula/parser`: `xl_calc/values` (values, errors, coercions), `xl_calc/eval` (`evaluate`/`evaluateFormula` with a core function set and a caller-supplied context for cells/ranges/names) and `xl_calc/deps` (`formulaReferences`, `DependencyGraph`, `topologicalOrder`, cycle detection). It is intentionally out of the core; tests run with `nimble test` inside `xl_calc/`.

## 7. Security (applies to all phases)

- Configurable limits with conservative defaults: maximum uncompressed size per part and in total, maximum compression ratio, maximum number of ZIP entries, maximum XML depth, maximum number of entities, maximum attribute length.
- ZIP entry paths: reject `..`, absolute paths and duplicate names.
- Never resolve external entities or DTDs (they are ignored or rejected).
- Every `raise` in the reader uses dedicated error types (`XlsxError`, `XlsxLimitError`, `XlsxFormatError`), with a message and the part/position.
- **Fuzzing:** own mutator over the corpus and/or AFL++/libFuzzer on the tokenizer, ZIP reader and styles reader. Criterion: no crashes, no unbounded memory consumption.

## 8. Exit criteria per milestone

| Milestone | Phases | Considered done when | Status |
|---|---|---|---|
| 1 | 0–1 | Lossless round-trip of the corpus; tokenizer/ZIP fuzzing with no crashes; baseline benchmarks published | Done |
| 2 | 2 | Reading 1M × 10 with bounded RAM; differentials OK with calamine/openpyxl | Done |
| 3 | 3–4 | Writing 1M × 10 in constant memory; XML parity with Excel files; files open cleanly in LibreOffice | Done |
| 4 | 5 | Styles, panes, validation, conditional formatting, tables and images verified; charts and macros preserved on edit | Done |
| 5 | 6–7 | Encrypted-file reading; reference rewriting; `_xlfn` prefixes | Done — 6.1, 6.2, 7.1, 7.2, 7.3, 7.4 and 7.5 complete for the core. 7.6 (`xl_calc`, the formula evaluator) is a separate package, out of scope for the core |

## 9. Code style and documentation

- Language: English for code, comments and new documentation (rule 2).
- Idiomatic Nim: `std/` first, `func` when there are no effects, `{.inline.}` only with a benchmark that justifies it. Compile without warnings.
- Type names in `PascalCase`, procs in `camelCase`; public API documented with `##`.
- Every public module includes `runnableExamples`. They must compile and pass under `nim doc`; `nimble docs` is the gate.
- `CHANGELOG.md` updated at every phase; `docs/DECISIONS.md` with date, discarded alternative and reason.
- `nimble docs` regenerates the HTML API reference into `docs/` (committed; GitHub Pages serves this directory via `docs/index.html` → `docs/xl.html`). Run it after adding or changing public API.

## 10. What NOT to do

- Do not rewrite `xl` from scratch or change its public API all at once.
- Do not add full chart creation or a formula evaluator before preservation, streaming and parity are closed.
- Do not use C bindings as a shortcut in the core (they are allowed as optional extras behind a flag and documented).
- Do not consider a feature done without a round-trip test and, when it is written, an XML parity test.
- Do not commit fixtures with an incompatible license or personal data.

## 11. Open questions (resolve in Phase 0 and record in `DECISIONS.md`)

1. Does `zippy` allow incremental reading or mmap? If not, own inflate or a contribution to zippy?
2. Which XML parser does `xl` use today and how much of the current performance is due to it?
3. Which of the listed features already exist (for example freeze panes) and with what fidelity?
4. License of the baseline (check the fork's `license.txt`; the sources are in Git history per `upstream/BASELINE.md`) and compatibility with the planned fixtures and dependencies?
5. Minimum supported Nim (version and memory managers supported)?
