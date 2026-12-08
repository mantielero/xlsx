# Baseline audit (Phase 0, task 0.1)

All new documentation follows the English-only rule in `AGENTS.md`. References use
`file:function (line)` and point at the code as cloned for this project.

## 1. Scope and baseline

| Item | Finding |
| --- | --- |
| Baseline | `mantielero/xlsx`, commit `3f4a3ee50eff48e03502a6d3a5dc335ff9ba00b6` (2024-07-13, "Merge pull request #6 from igordsm/date-1900"), remote `origin = https://github.com/mantielero/xlsx`. |
| Source layout | `xl.nim` (3749 lines) plus `xlsx/private/xn.nim` (707 lines), at repository root. |
| Version / toolchain | `xlsx.nimble:9-17`: version 1.1.0, `nim >= 1.6.0`, `zippy >= 0.10.4` (installed locally: zippy 0.10.20). |
| License | MIT (the upstream project). Copyright headers were in the original `xl.nim`/`xn.nim`/nimble; they have been replaced in this repository. |
| Files reviewed | `xl.nim`, `xlsx/private/xn.nim`, `readme.md`, `changelog.md`, `xlsx.nimble`, `tests/dates/tdates.nim`, all `examples/*.nim`, `docs/index.html` (generated API docs). |
| Tests present | One test file, `tests/dates/tdates.nim` (5 date assertions). `xlsx.nimble` defines only `example` and `sweep` tasks; **there is no `nimble test` task**, so the rule "run `nimble test` after every change" cannot be satisfied until Phase 0.6 adds it. |

### Discrepancy with `AGENTS.md`

`AGENTS.md` section 1.1 and Phase 0 assume a read-only copy of the original
repository at `upstream/xl/`. That directory does not exist: the user replaced it
with a clone of the `mantielero/xlsx` fork at the repository root. **The fork at the
root is the baseline and source of truth from now on**; all citations below refer
to it. Task 0.7 should record the commit hash in `upstream/BASELINE.md` (or an
agreed replacement path).

## 2. How ZIP/OPC and XML are handled today

### 2.1 ZIP (`zippy`)

- `xl.nim:load (2253-2259)` opens the archive with `openZipArchive(path)`, iterates
  `reader.walkFiles` and calls `reader.extractFile(file)` for **every** entry,
  storing each result as a `string` in `XlsxWorkbook.contents`, then closes the reader.
- In zippy 0.10.20 `openZipArchive` memory-maps the file
  (`zippy/ziparchives.nim:190-194`), parses the central directory including ZIP64
  (`:199-239`), and `extractFile` inflates the **whole** entry into a new `string`
  and verifies CRC32 (`zippy/ziparchives.nim:39-93`).
- `xl.nim:save (2192-2207)` creates a fresh `ZipArchive`, puts every part into
  `archive.contents` as a `string` and calls `writeZipArchive`; zippy compresses
  every entry in memory (`zippy/ziparchives_v1.nim:526-534`).
- There is no chunked/callback inflate in the public zippy API: `uncompress`
  returns a complete string (`zippy.nim:100-177`) and the exported `inflate`
  still requires the full destination string (`zippy/inflate.nim:268`).
  Consequence: peak memory scales with the largest uncompressed part (typically
  `sheetN.xml`) and with the sum of all parts during save. No OPC layer exists:
  `[Content_Types].xml` and `.rels` are modelled as tables of records in
  `xl.nim:1390-1481` (`XlsxTypes`, `XlsxRels`, `load`/`save`), but unknown parts are
  only opaque strings.

### 2.2 XML

- `xlsx/private/xn.nim:8-12` states that `XlsxNode` is copied from `std/xmltree` and
  `std/xmlparser`. `parseXn (345-347)` calls `parseXml (306-347)`, which uses
  `std/parsexml.XmlParser` with `{reportWhitespace}` and builds a **full DOM**
  (`XlsxNode`, `xn.nim:14-40`). `xl.nim:parse (513-516)` converts a raw part to DOM
  lazily, once, on first access.
- `xl.nim:parseExperimental (1673-1716)` and `iterator cells (2517-2550)` avoid a
  whole-sheet DOM by extracting the raw `<sheetData>...</sheetData>` substring
  (`extractSheetData (1660-1672)`) and scanning it with `XmlParser.find`
  (`xn.nim:658-693`) and `parseIgnoreChild (695-707)`. They still allocate the
  entire `sheetData` string and build a small DOM per cell/row.
- Namespaces are resolved per node by walking parents (`xn.nim:findPrefix (388-396)`,
  `findNs (398-406)`, `tag (419-441)`), not once at the root. Matching uses
  `(ns, localName)` (`XlsxNsName`, `xn.nim:23-25`). Namespace URI constants are
  transitional only (`xl.nim:29-38`, e.g. `NsMain`); **OOXML Strict URIs are not
  recognised**. Prefixed tags such as `x:row` work if the prefix is declared.
- Entities: `xmlEntity` events become `xnEntity` nodes holding the entity name
  (`xn.nim:300-303`), `innerText (64-76)` concatenates that raw name, and `$`
  re-emits `&name;` (`xn.nim:202-205`). There is no explicit decoding and no
  `_xHHHH_` OOXML escape handling. CDATA is kept (`xn.nim:297-299`, `198-201`);
  comments/PIs are ignored (`xn.nim:258-260`). UTF-16/BOM handling is entirely
  delegated to `std/xmlparser`; no explicit check exists.
- Serialisation is `$$` (`xn.nim:338-340` → `add (137-208)`), which adds a fixed
  XML header (`xlHeader`, `xn.nim:42`) and rewrites whitespace, indentation and
  attribute order. `expand`/`shrink` (`xl.nim:478-508`) enforce ECMA-376 child
  order and delete empty children; `shrink` can drop empty elements that carry
  no attributes.
- Errors: only `XlsxError` (`xl.nim:91-92`) and `XlsxParserError` (`xn.nim:218-227`)
  exist. There are no `XlsxLimitError`/`XlsxFormatError`, no size/ratio/depth/entity
  limits, no ZIP path validation, no duplicate-entry rejection (the `contents`
  table silently overwrites duplicates at `xl.nim:2257-2258`), and no explicit DTD
  or external-entity handling. Input is effectively trusted.

## 3. Feature matrix

"Preserve" means: opening a file, touching an unrelated cell, and saving.
Note that *no* mode is byte-for-byte at the ZIP level: `save` recompresses every
part (`xl.nim:2204-2207`). Unparsed sheets are copied as raw XML strings
(`saveSheets (1985-1987)` skips them), while parsed sheets are rewritten through
the DOM (`$$`). Untouched OPC parts keep their XML bytes but are recompressed.

| Feature | Read | Write | Preserve on save / on row-column edits |
| --- | --- | --- | --- |
| Cell styles (numFmt, font, fill, border, alignment, protection) | Yes: `parseNumFmt` (`xl.nim:1005`), `parseFont` (`:1043`), `parseFill` (`:1092`), `parseBorder` (`:1146`), `parseAlignment` (`:921`), `parseProtection` (`:956`); getters `fetchStyle`/`style` (`:3531`, `:3577`). `apply*` flags ignored (`:1002-1004`). | Yes: `applyNumFmt` (`:1023`), `applyFont` (`:1069`), `applyFill` (`:1120`), `applyBorder` (`:1165`), `newChildAlignment` (`:937`), `newChildProtection` (`:963`), `applyStyle` (`:3587`), `XlsxSharedStyles.save` (`:1291`). | Partial: `XlsxSharedStyles.save` duplicates `styles.xml` (`:1332`) and appends new `xf`/format records, so unknown style children survive; but parsed sheets rebuild all cell/row/col style ids (`saveSheets :2006-2047`) and empty `<sheetData/>`-style nodes can be removed by `shrink` (`:497`). |
| `dxfs`, named cell styles (`cellStyles`), theme colours | No model. | No API. | Yes, as raw XML inside the duplicated `styles.xml` (`XlsxSharedStyles.save :1332`) and `themeN.xml` raw part (`load :2256-2259`, `save :2204-2207`). |
| Rich strings | Yes: `XlsxRiches.load` (`:1238`), `parseRpr` (`:1182`), `XlsxSharedStrings.getRiches`/`get` (`:1262-1268`), `parseCell` (`:1620-1658`). | Yes: `XlsxRiches.save` (`:1226`), `applyRpr` (`:1203`), `riches=` (`:3487`). Writes `<r><rPr/><t xml:space="preserve">`. | Partial: existing untouched shared strings are preserved by `XlsxSharedStrings.save` (`:1249-1257`, dup + new `<si><t>` only), but a rich cell is converted to `inlineStr` on read (`:1638-1640`, `:1754-1756`) and re-emitted from the limited `XlsxFont` subset, dropping unsupported `rPr`/phonetic children. `value=` clears `riches` (`:3414-3419`). |
| Formulas (plain, shared `t="shared"`, array `t="array"`) | Plain text only: `parseCell` (`:1627`) and `parse` (`:1743`) copy `<f>.innerText`; getters `formula` (`:3502`). Shared/array attributes (`t`, `ref`, `si`, `cm`) are ignored; follow-up cells of a shared formula have no `<f>` and are lost as formulas. | `formula=` (`:3506`) and `saveSheetData` (`:1948`) write `<f>text</f>` with no attributes and no leading `=`. No `_xlfn.` prefixes, no dynamic-array handling. | No: attributes and cached values are regenerated (`:1948-1968`), `calcChain` is deleted (`saveSheetRecords :2150-2154`) and `fullCalcOnLoad=1` is forced (`:2166-2170`). Insert/delete/move explicitly do **not** rewrite formula references (`move :3229-3243`, `insertRow :3245`, `deleteRow :3269`, `insertCol :3293`, `deleteCol :3317`). |
| Cached formula values / date detection | `<v>` read verbatim into `cell.value` (`:1628`, `:1744`). Dates are **not** inferred from `numFmtId`: only the explicit `date` getter (`:3463`) / `date=` (`:3473`) and `tests/dates/tdates.nim` handle the 1900 serial system; no 1904 support. | `<v>` written verbatim (`:1968`); `DateTime` serialised by `value=` (`:3422-3424`). | No: cached values are tied to the cell object and recalculation is forced on load (`:2166-2170`). |
| Hyperlinks | External only: `parse` resolves `r:id` through sheet rels and stores the target (`:1803-1813`); `hyperlink` getter (`:3517`). Internal links (`location`, no external target) are ignored. | `hyperlink=` (`:3521`), `saveSheetData*` creates an external relationship (`:1898-1900`, `:1970-1972`) and `saveSheets` writes `<hyperlinks>` (`:2079-2090`). | No: `saveSheets` removes all external rels (`removeExternal :1474`, called at `:2000`) and rebuilds the `<hyperlinks>` element; tooltip/display/location attributes are dropped. |
| Merged cells | Yes: `parse` reads `ref` into `HashSet[XlsxRCRC]` (`:1794-1797`); `merges` iterator (`:2992`). | `merge`/`unmerge` (`:3349`, `:3341`); `saveSheets` rewrites `mergeCells` with a `count` (`:2067-2077`). | Semantic yes, byte-level no (DOM rewrite). `movecopy (3161)` moves merged ranges that lie fully inside a moved range (`:3211-3227`) and raises if a merge would be split (`:3220-3223`). Merges outside a moved range are untouched. |
| Insert/delete rows and columns | N/A (structural edit). | `insertRow` (`:3245`), `deleteRow` (`:3269`), `insertCol` (`:3293`), `deleteCol` (`:3317`), based on `movecopy` (`:3161`). | No reference rewriting anywhere: doc comments state that formula, table and other references are not changed (`:3231`, `:3239`, `:3247`, `:3271`, `:3295`, `:3319`). Row/col styles and merged ranges are moved; names, validation, conditional formatting, tables, hyperlinks and drawing anchors are not. |
| Freeze / split panes | No API; listed as a TODO in `xl.nim:10-13`. | No API. | Yes as raw XML: `sheetViews` is kept in the sheet DOM (`saveSheets :1975-1994`); only `tabSelected` is removed for inactive sheets (`:2101-2104`). Unparsed sheets keep raw bytes. |
| AutoFilter | No API. | No API. | Yes as raw XML for parsed sheets (`autoFilter` is in the schema order list, `saveSheets :1975-1983`, and `expand`/`shrink` keep non-empty children, `xl.nim:478-508`); raw bytes for unparsed sheets. Filter state is not modelled or rewritten. |
| Data validation | No API. | No API. | Yes as raw XML (`dataValidations` in the order list at `:1978`); ranges are not adjusted on row/column edits. |
| Conditional formatting (incl. x14 extensions) | No API. | No API. | Yes as raw XML (`conditionalFormatting`/`extLst` in the order list at `:1978-1983`); `x14` subtrees survive because they are untouched DOM/raw parts. No modelling, no range rewriting. |
| Tables (`tableN.xml`, structured refs) | No API. | No API. | Yes for the package: table parts stay opaque in `contents` (`load :2256-2259`, `save :2204-2207`), `tableParts` remains in the sheet DOM (`:1982`), sheet rels are saved (`:2133-2134`) and content-type overrides are copied (`:2150-2158`). Structured references in formulas are text only, so they are not rewritten after edits. |
| Images (`drawingN.xml`, media) | No API; no PNG/JPEG header parsing. | No API. | Yes when merely editing a cell: `drawing` is in the sheet order list (`:1981`), internal drawing/image rels survive (`saveSheets :2133-2134`) and media parts stay raw. Exception: `XlsxSheet.copy` explicitly deletes `drawing`/`legacyDrawing` (`copy :2602-2628`). |
| Charts | No API. | No API (TODO at `xl.nim:13`). | Same as images: drawing parts and rels are preserved; chart XML is opaque. Deleted by `XlsxSheet.copy` (`:2626-2627`). |
| Comments (legacy notes + VML; threaded) | No API. | No API. | Legacy comments/VML and `legacyDrawing` survive as raw parts/DOM (`:1981-1983`); threaded comments are opaque too. `XlsxSheet.copy` deletes `legacyDrawing` (`:2627`). |
| Defined names | No API. | No API. | Yes as raw XML: `definedNames` is in the workbook order list (`:2109-2113`) and `workbook.xml` is only duplicated/reordered (`:2115-2173`). Not adjusted on sheet rename (`name= :2652-2659`), sheet move/delete, or row/column edits. |
| Macros (`vbaProject.bin`, `.xlsm`) | No explicit `.xlsm` support; binary part would be read as an opaque string (`load :2256-2259`). | No API. `save` selects a content type only for `.xltx`, everything else gets `MimeSheetMain` (`:2197-2198`). | Package parts and rels are copied, but saving an `.xlsm` would mislabel the main part; macro behaviour is unverified. |
| Document properties (`core.xml`, `app.xml`) | Yes, 13 fields: `XlsxProperties.load` (`:1483-1497`). | Yes: `XlsxProperties.save` (`:1499-1531`), `properties`/`properties=` (`:2483-2490`). Missing parts are created (`:2244-2251`, `:2314-2315`). | Partial: DOM is duplicated (`:1500-1501`) and unknown children survive, but known fields are replaced (`:1509-1528`) and `xsi:type="dcterms:W3CDTF"` is always added for created/modified (`:1530-1531`). `custom.xml` is opaque. |
| Sheet protection | Yes: `XlsxSheetProtection.load` (`:1533-1555`), `protection` getter (`:2670`). | Yes: `save` (`:1557-1593`), `protect` with legacy 16-bit hash (`:2679-2709`). No SHA-512 / modern algorithm support. | Partial: `none(password)` keeps the old hash (`:1582-1584`); supplying a new password deletes `algorithmName`/`hashValue`/`saltValue`/`spinCount` (`:1590-1593`), i.e. modern protection loses its parameters. |
| Hidden sheets / rows / cols / outline metadata | Yes: sheet `state` (`:2285-2289`), rows (`:1724-1737`), cols (`:1776-1792`); getters `hidden` (`:3389`). | Yes: `hidden=` (`:3393`), row height/outline fields written at `:1917-1928`, col width/hidden at `:2043-2063`. | Partial: row/col records are regenerated for parsed sheets; `customWidth` is deliberately not written (`:2052-2053`, `:2056`); `outlineLevel`, `thickTop`, `thickBot` survive after the 1.1.0 fix (`changelog.md:5`). |
| Pivot tables, slicers, form controls, OLE objects, external links | No API. | No API. | Package-level yes: parts are opaque strings, `pivotCaches`/`externalReferences` are in the workbook order list (`:2110-2112`), `oleObjects`/`controls` in the sheet order list (`:1982`). `copy(xs)` deletes drawings only (`:2626-2627`). |

## 4. Answers to the open questions in `AGENTS.md` section 11

1. **zippy incremental / mmap?** The file is memory-mapped by zippy, but entry data
   is always inflated into a complete `string`. There is no public chunked inflate
   API in the installed 0.10.20. Phase 1.1 must decide between a private
   streaming inflater (32 KB window) or an upstream zippy contribution; record the
   decision in `docs/DECISIONS.md`.
2. **XML parser and its share of runtime?** `std/parsexml.XmlParser` via a DOM
   copied into `xlsx/private/xn.nim`; the whole part is parsed on first access. The
   `experimental` path only skips the sheet-level DOM, it is not streaming. No
   benchmark exists yet, so no performance share can be claimed.
3. **Which listed features already exist?** See the matrix: styles, rich strings,
   plain formulas, external hyperlinks, merges, row/column structural edits, sheet
   protection and core/app properties exist; everything else is either preserved
   as opaque XML/parts or absent (freeze panes, images, charts, validation,
   conditional formatting, tables, names, macros).
4. **Licence?** MIT (upstream). Compatible with future fixtures; the code has
   since been rewritten in this repository.
5. **Minimum Nim / memory manager?** `nim >= 1.6.0`; changelog 1.1.0 mentions ARC/ORC
   fixes. No CI files exist in the clone, and no `nimble test` task is defined.

## 5. Risks carried into Phase 1

- Loading a workbook materialises every ZIP entry and every parsed part as a
  `string`/DOM; peak memory is not bounded for large sheets.
- Serialisation (`$$`) changes whitespace and attribute order even for untouched
  parsed sheets; byte-identical round-trip is impossible with the current path.
- `saveSheetRecords` drops `calcChain` and rewrites content types/rels, so
  extension parts can be misclassified.
- No input validation at all: hostile ZIP/XML can trigger unbounded allocation,
  duplicate-name overwrites or path traversal in principle.
- No tests beyond `tests/dates/tdates.nim`; golden tests for the public API
  (Phase 0.7) must be created before refactoring.

## 6. Findings added by the differential-read tests (task 0.4)

- `XlsxRels.nextId (xl.nim:1428-1434)` started at `rels.len + 1` but never
  incremented `n` after a collision. A workbook with relationship IDs `rId3`
  and `rId6` (`tests/fixtures/closedxml/inlined_richtext.xlsx`) therefore hung
  in `createSharedStrings (xl.nim:2239-2243)`. Fixed by adding `inc n`; no API
  change.
- `XlsxRiches.load (xl.nim:1238-1246)` iterates only `<r>` children. A direct
  `<t>` inside `<is>` (`calamine/richtext-namespaced.xlsx:A1` and all inline
  strings in `closedxml/inlined_richtext.xlsx`) is dropped. Curated for 2.1/5.1.
- `parseCell (xl.nim:1620-1658)` copies `<v>` verbatim for `t="b"`, so booleans
  appear as `1`/`0` instead of `TRUE`/`FALSE`. Curated for 2.1.
- Strict OOXML URIs are absent from the namespace constants (`xl.nim:29-38`),
  so `load (xl.nim:2254-2298)` creates no sheets for Strict fixtures even when
  calamine reads them. Curated for 1.4/1.5.

The complete machine-readable list is in
`tests/fixtures/differential_expectations.json`; the comparison rules are in
`tests/fixtures/DIFFERENTIALS.md`.
