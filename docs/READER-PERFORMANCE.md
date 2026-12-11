# Reader performance (streaming)

Branch: `perf/reader-optimization` (baseline commit measured: `c910964`).

## Goal

Reduce `openReader` (streaming iterator) wall-clock time while keeping its low
peak RSS. Baseline reported in the task: workbook 0.79 s / 127 MiB, streaming
1.65 s / 16 MiB (100k rows × 10 cols, numbers). Those absolute numbers were from
another machine; measurements below were reproduced on this machine before/after
the changes.

## Benchmark method

- Nim 2.2.14, `-d:release --mm:orc`, Linux x86_64.
- One process per measurement via `bench/time_one.py` (wall-clock, peak RSS
  `ru_maxrss`).
- Datasets generated in `bench/data/` by `bench/build/generate`.
- Workload: consume all sheets, rows and cells; compute the same checksum as the
  existing bench adapters (`count`, numeric sum, text length, error count).
- `bench/nim/bench_read_stream.nim` measures `openWorkbook` and `openReader`
  (ssmMemory/lazy/mmap) with open/iterate/close phases and equivalent checksum.

## Baseline / diagnosis (this machine, numbers 100k×10)

Before optimization (`bench/build/read_xl` vs `bench/build/read_xl_stream`,
same checksum):

- `openWorkbook` (DOM/editor): ~1.49–2.60 s, ~502 MiB RSS.
- `openReader` (streaming, ssmMemory): ~1.83 s, ~16 MiB RSS.
- `bench_read_stream` showed streaming open time dominated by metadata loading:
  `loadSheetMetadata` tokenized the full worksheet XML, including `<sheetData>`.
  Row iteration also accumulated cells in a per-row `Table[int, XlsxStreamCell]`.

## Changes

1. `fb2e74e` `Optimize streaming reader row construction and metadata pass`
   - Replaced per-row `Table` cell accumulation with a reusable sequential
     `seq[XlsxStreamCell]` buffer (high-water reset), preserving sparse/gap/
     explicit/out-of-order cell semantics.
   - Skipped `<sheetData>` content during the metadata pass by draining tokens to
     the matching end tag (metadata only needs elements outside `sheetData`).
2. `de420e4` `Reduce streaming reader string churn in hot path`
   - Parsed integer attributes from slices, appended XML text slices directly,
     reset reusable value buffers.
3. `0bb7cde` `Reduce tokenizer overhead for streaming reader hot path`
   - Avoided per-attribute namespace string allocation; parsed cell type codes
     from slices.

No public API changes. No writer/formula/evaluator/edit-architecture changes.

## After (n=5, numbers/dates; n=3 for strings mode check)

| Case | Impl | Mean | sd | IC95% | Min | Max | RSS mean |
|---|---|---:|---:|---:|---:|---:|---:|
| numbers 100k×10 | openWorkbook | 1.401 s | 0.006 s | ±0.006 s | 1.394 | 1.407 | 502.0 MiB |
| numbers 100k×10 | openReader (stream) | 0.994 s | 0.007 s | ±0.006 s | 0.983 | 1.001 | 16.0 MiB |
| dates 100k×10 | openWorkbook | 1.579 s | 0.017 s | ±0.015 s | 1.561 | 1.601 | 525.2 MiB |
| dates 100k×10 | openReader (stream) | 1.155 s | 0.010 s | ±0.009 s | 1.140 | 1.168 | 16.0 MiB |
| strings 100k×10 | openReader (stream, memory) | 1.804 s | 0.008 s | ±0.007 s | 1.794 | 1.814 | 161.1 MiB |

Shared-string modes (strings 100k×10, n=3, `bench_read_stream`, wall+RSS only):

| Mode | Mean | sd | IC95% | RSS mean |
|---|---:|---:|---:|---:|
| ssmMemory | 1.976 s | 0.016 s | ±0.018 s | 165.1 MiB |
| ssmLazy | 1.972 s | 0.037 s | ±0.042 s | 98.7 MiB |
| ssmMmap | 2.485 s | 0.046 s | ±0.052 s | 97.9 MiB |

`openWorkbook` strings 100k×10 was not completed within the 300 s per-run limit
used during this pass (needs a dedicated long run/profiling).

## Quick profiling (`perf stat`, numbers 100k×10, n=1)

- `openReader` (streaming): 1.010 s elapsed, 4,245,060,747 cycles, 17,535,693,500 instructions, 1,047,861 cache-misses, 1.005 s user.
- `openWorkbook` (DOM): 1.469 s elapsed, 4,976,820,347 cycles, 16,040,876,501 instructions, 8,974,854 cache-misses, 1.174 s user / 0.293 s sys.

This confirms lower cache-miss/RSS pressure for streaming; CPU remains dominated
by XML parsing/ZIP decode/string handling. No flamegraph was captured.

## Correctness

Passed after changes:

- `tests/unit/txmlio.nim`
- `tests/integration/tstream.nim` (covers ssmMemory/lazy/mmap)
- `tests/integration/tdifferential_stream.nim`
- `tests/unit/tbookapi.nim`

Full `nimble test` was not rerun on the perf branch before merge.

## Remaining work / bottlenecks

- Profile with `perf`/flamegraph (ZIP inflate vs tokenizer vs cell decode vs
  shared-string decode) and record evidence.
- Complete the matrix: 10k/1M, strings unique/repeated, mixed, sparse; run all
  shared-string modes with equivalent workloads.
- Measure workbook strings 100k+ and compare DOM vs streaming on the same data.
- Compare against calamine/xlsxio with equivalent workloads.
- Investigate shared-string decode/index cost (dominant for strings) and ZIP
  inflate only if profiling justifies it.
