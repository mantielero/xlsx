---
title: "Benchmarks"
description: "Read and write performance compared across spreadsheet libraries and languages."
---

This comparison measures a single representative workload: **100,000 rows × 10 columns** of numeric data (a large worksheet). Times are wall-clock seconds; memory is peak RSS. Lower is better.

Libraries that only support reading are marked **N/A** for writing.

## Results (numbers, 100k rows × 10 cols)

| Operation | Library | Language | Time | Peak RSS | Notes |
|---|---|---:|---:|---:|---|
| Read | **xlsx** (this repo, editor) | Nim | 0.79 s | 127 MiB | `openWorkbook` (DOM/editor) |
| Read | **xlsx** (this repo, streaming, eager default) | Nim | 0.83 s | 16 MiB | `openReader` default (`readSheetMetadata=true`), n=5 mean |
| Read | **xlsx** (this repo, streaming, deferred metadata) | Nim | 0.68 s / 0.90 s | 16 MiB | `deferSheetMetadata=true`; 0.68 s rows-only, 0.90 s total including explicit metadata load, n=5 mean |
| Read | **xlsx** (this repo, streaming, metadata disabled) | Nim | 0.58 s | 16 MiB | `readSheetMetadata=false` (rows only, no metadata), n=5 mean |
| Read | khchen/xl (original) | Nim | 11.13 s | 5,418 MiB | Original `xl` this project forked from (`xl.load`) |
| Read | ringabout/xlsx | Nim | 0.40 s | 127 MiB | Read-only parser (`parseExcel`) |
| Read | calamine | Rust | 0.33 s | 73 MiB |  |
| Read | xlsxio | C | 0.50 s | 16 MiB | Streaming reader |
| Read | OpenXLSX | C++ | 0.47 s | 310 MiB |  |
| Read | opendocs (nimbase) | Nim | 36.39 s | 7,881 MiB | `getRows` formatted-string grid; high variance/RSS (n=3) |
| Write | **xlsx** (this repo, editor) | Nim | 5.17 s | 5,332 MiB | DOM/editor write |
| Write | **xlsx** (this repo, streaming) | Nim | 0.29 s | 44 MiB | Constant-memory streaming writer |
| Write | khchen/xl (original) | Nim | 9.34 s | 5,953 MiB | Original `xl` API |
| Write | ringabout/xlsx | Nim | N/A | N/A | Read-only library (no writer) |
| Write | rust_xlsxwriter | Rust | 0.71 s | 109 MiB |  |
| Write | libxlsxwriter | C | 1.06 s | 121 MiB |  |
| Write | xlsxio | C | 4.02 s | 16 MiB |  |
| Write | OpenXLSX | C++ | 6.88 s | 380 MiB |  |
| Write | opendocs (nimbase) | Nim | not measured | not measured | Writer exists; 100k not run (10k numbers: 11.87 s, 59 MiB) |

## Notes

- **xlsx (this repo)** is measured in two modes: the ergonomic editor API (materializes the workbook) and the streaming reader/writer (bounded memory). The streaming writer is the right choice for large exports; the streaming reader keeps RSS flat when reading large sheets.
- **khchen/xl** is the original Nim library this project was forked from.
- **ringabout/xlsx** (https://github.com/ringabout/xlsx) is a Nim XLSX parser; it supports reading (`parseExcel`) but not writing workbooks.
- **opendocs** (https://github.com/nimbase/opendocs) is a Nim multi-format document library. Its XLSX read bench uses `getRows` (formatted string grid, full sheet in memory), so the read path is not directly equivalent to typed cell iteration; the 100k numbers read showed high variance (25.6–55.3 s, n=3) and ~7.9 GiB RSS, and the 100k strings read crashed (SIGSEGV). Writing was measured at 10k only.
- The reference libraries (calamine, rust_xlsxwriter, libxlsxwriter, xlsxio, OpenXLSX) are measured with the same dataset and harness as the rest of the project.
- Numbers come from the local `bench/` harness on Linux x86_64 (same machine, release builds). `khchen/xl` and `ringabout/xlsx` were measured with the same dataset/checksum; the rest match the recorded 100k-numbers runs in `bench/RESULTS.md`.

## Reproduce

The full harness lives in [`bench/`](https://github.com/mantielero/xlsx/tree/main/bench) (datasets, external reference builds, runners, and raw results).

```bash
./bench/setup.sh
python3 bench/bench.py prepare --levels 10k 100k
python3 bench/bench.py run --levels 10k 100k
python3 bench/bench.py report
```

See [`bench/RESULTS.md`](https://github.com/mantielero/xlsx/blob/main/bench/RESULTS.md) for the full matrix (10k/100k/1M rows, numbers/strings/dates) and environment details.
