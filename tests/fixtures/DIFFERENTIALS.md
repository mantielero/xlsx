# Differential read tests (Phase 0, task 0.4)

This directory contains precomputed cell values used by
`tests/integration/tdifferential.nim` to compare the baseline `xl` reader with
two independent readers.

## Files

| File | Purpose |
| --- | --- |
| `reference.json` | Normalized values read from every fixture with calamine 0.38.0 and openpyxl 3.1.5, plus the raw source dumps. |
| `differential_expectations.json` | Curated source disagreements and known `xl` gaps. Every entry must be observed by the test; unexpected or stale entries fail the test. |
| `manifest.tsv` | Fixture provenance and checksums (task 0.2). |

## Normalization

- Numbers are compared as IEEE-754 doubles with relative tolerance `1e-12`.
- Dates are compared by their raw Excel serial number. Calamine's ISO text and
  openpyxl's date objects are kept in the source dumps for auditing.
- Booleans are normalized to `TRUE`/`FALSE` in the reference. `xl` currently
  returns the cached `1`/`0`; that gap is curated.
- Error cells are normalized to their error text (`#DIV/0!`, `#N/A`, ...).
- Empty cells are omitted.

Calamine is the canonical source when the two readers disagree. Disagreements
are never discarded: they are recorded in `reference.json` and must also appear,
with a reason and a target task, in `differential_expectations.json`.

## Regenerating the reference

```bash
cargo build --manifest-path tools/reference_calamine/Cargo.toml
python3 -m venv /tmp/opencode/openpyxl-venv
/tmp/opencode/openpyxl-venv/bin/pip install -r tools/reference_openpyxl/requirements.txt
/tmp/opencode/openpyxl-venv/bin/python tools/generate_reference.py
nimble test
```

The generator verifies the committed fixture checksums from `manifest.tsv` and
writes deterministic JSON (sorted keys, no timestamps).

## Phase 2 streaming differential (task 2.8)

`tests/integration/tdifferential_stream.nim` compares the streaming reader
(`openReader`) against all canonical cells, with no curated differences. It
checks 25 fixtures, 42 worksheets and 2980 cells, including the Strict OOXML
sheets skipped by the legacy test, and also rejects non-empty streamed cells
that the reference does not contain. Literal CRLF and CR are normalized to LF
by the tokenizer, as required by XML 1.0; `&#13;` remains a carriage return.

## Known baseline gaps pinned by the 0.4 test

These gaps belong to the legacy `xl.load` API and are kept to preserve the
Phase 0 contract. The Phase 2 streaming reader has none of them.

| Area | Fixtures | Observed gap | Target phase |
| --- | --- | --- | --- |
| Strict OOXML | `calamine/strict_iso_paths.xlsx`, `apache_poi/SampleSS.strict.xlsx`, `apache_poi/SimpleStrict.xlsx` | `xl.load` succeeds but no sheet is visible because only transitional namespaces are recognized. | 1.4 / 1.5 |
| Inline strings | `calamine/richtext-namespaced.xlsx`, `closedxml/inlined_richtext.xlsx` | Direct `<t>` children of `<is>` are ignored; only `<r>` runs are collected. | 2.1 / 5.1 |
| Booleans | `libxlsxwriter/types02.xlsx` | Cached booleans are exposed as raw `1`/`0` instead of `TRUE`/`FALSE`. | 2.1 |

The test also covers a bug fixed while adding these tests:
`XlsxRels.nextId()` did not increment its counter and hung forever when a
workbook had non-contiguous relationship IDs (`closedxml/inlined_richtext.xlsx`).
