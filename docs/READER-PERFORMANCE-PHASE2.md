# Reader performance phase 2 (profiling)

Branch: `perf/reader-profile` (from `perf/reader-hotpath` / `d7475a3`).

## Baseline (this machine, 2026-12-11, Nim 2.2.14 `-d:release --mm:orc`)

Dataset: `bench/data/numbers_100k.xlsx` (100,000 rows × 10 cols), 5 runs,
`bench/time_one.py` (wall + peak RSS), full consumption + checksum.

| Impl | Mean | sd | IC95% | Min | Max | RSS mean | Checksum |
|---|---:|---:|---:|---:|---:|---:|---|
| `openWorkbook` (DOM/editor) | 1.523 s | 0.174 s | ±0.153 s | 1.409 | 1.832 | 502.1 MiB | count=1000000 sum=499999500000.000000 |
| `openReader` (streaming) | 0.953 s | 0.008 s | ±0.007 s | 0.946 | 0.964 | 16.1 MiB | same |

`bench_read_stream` phase split (numbers 100k, 1 run, same build): workbook
open 0.75 ms / iter 1656 ms / close 21 ms; streaming memory open 407 ms / iter
733 ms / close 0.15 ms (lazy/mmap similar).

## Internal profiling (`-d:xlsxProfile`)

Coarse stage counters added in `xlsx/reader/stream.nim` (compile-time only; no
normal-build overhead intended). `bench_read_xl_stream.nim` prints
`xlsxProfileReport()` when built with `-d:xlsxProfile`.

### Numbers 100k (ssmMemory default)

- openTotal 379 ms (metadata 378 ms; loadStyles/sharedStrings/docProps ~0)
- rowsTotal 657 ms (zip read 175 ms, tokenize+loop 482 ms)
- rows=100000 cells=1000000

### Strings 100k

- openTotal 1119 ms (sharedStrings load 682 ms, metadata 437 ms)
- rowsTotal 728 ms (zip read 182 ms, tokenize+loop 546 ms)
- sharedStringsCount=1000000

### Dates 100k

- openTotal 449 ms (metadata 449 ms)
- rowsTotal 731 ms (zip read 195 ms, tokenize+loop 536 ms)

## Findings

- Metadata pass is expensive for all datasets because it still token-drains the
  full `<sheetData>` body. A byte-level skip was prototyped but reverted after a
  chunk-boundary bug; needs a correct implementation.
- Strings are dominated by shared-string loading/index+decode (682 ms of 1119 ms
  open) in memory mode.
- Row iteration cost is mostly tokenization/parse loop (~480–546 ms) plus ZIP
  read/decompression (~175–195 ms).
- `perf`/flamegraph could not be captured (`kernel.perf_event_paranoid`); only
  internal counters were used.

## Optimization applied (this phase)

`75793b0` `Decode memory-mode shared strings in a single pass`

- `ssmMemory` now decodes shared strings during one tokenizer pass
  (`collectSharedStringsFromString`) instead of indexing spans then decoding
  each span again.
- `ssmLazy`/`ssmMmap` keep the span/index path (random access needed).

Measured after change (strings 100k, 3 runs, same harness):

| Mode | Mean | sd | IC95% | RSS mean |
|---|---:|---:|---:|---:|
| memory | 1.634 s | 0.002 s | ±0.002 s | 133.3 MiB |
| lazy | 1.954 s | 0.005 s | ±0.006 s | 104.0 MiB |
| mmap | 2.520 s | 0.040 s | ±0.045 s | 104.8 MiB |

Numbers 100k sanity after change: 1.002 s mean (sd 0.015), 16.0 MiB RSS.

## Not done (next)

- Correct byte-scan skip for metadata `sheetData` (prototype reverted: chunk-boundary bug).
- Reduce shared-string load cost further (lazy/mmap still index+decode separately; mmap slower).
- Full matrix (10k/100k/1M, numeric/repeated-text/unique-text/mixed/sparse) × ssmMemory/lazy/mmap, 5 runs each.
- Flamegraph when `perf` is available (blocked by `kernel.perf_event_paranoid`).
- Differential/large-file stress runs beyond existing suites.

## Actualización: API aditiva de metadata diferida (`perf/reader-initialization`)

Se añadió `deferSheetMetadata` (default `false`) y API pública
`loadSheetMetadata(reader, sheet)` / `loadSheetMetadata(sheet)` +
`metadataLoaded(sheet)` + `XlsxSheetMetadataState`.

Semántica:
- `readSheetMetadata=true, deferSheetMetadata=false`: comportamiento actual (eager).
- `readSheetMetadata=true, deferSheetMetadata=true`: `openReader` no carga metadata de hoja; queda `xmsDeferred` y se carga bajo demanda.
- `readSheetMetadata=false`: `xmsNotRequested`; no se carga automáticamente ni bajo demanda. `readSheetMetadata` tiene precedencia sobre `deferSheetMetadata`.

La carga diferida reabre la entrada ZIP de la worksheet (stream fresco), es
idempotente tras éxito, y funciona antes/después/sin iteración de filas; falla
tras `close()` o si el XML es inválido (estado `xmsError`, reintentable). No
cambia `rows()`.

Medición local (release, 100k×10, una corrida orientativa):

| Dataset | modo | open ms | first row ms | iter ms | meta ms | total sin meta | total con meta |
|---|---:|---:|---:|---:|---:|---:|---:|
| numbers_100k | eager | 238.2 | 0.47 | 588.7 | 0.0 | 826.9 | 826.9 |
| numbers_100k | deferred | 0.4 | 0.46 | 595.9 | 225.2 | **596.4** | 821.6 |
| numbers_100k | disabled | 0.5 | 0.58 | 570.7 | 0.0 | 571.2 | 571.2 |
| strings_100k | eager | 642.6 | 0.43 | 691.6 | 0.0 | 1334.2 | 1334.2 |
| strings_100k | deferred | 403.2 | 0.41 | 686.4 | 242.6 | **1089.6** | 1332.3 |
| strings_100k | disabled | 434.6 | 0.41 | 711.6 | 0.0 | 1146.2 | 1146.2 |

Lectura: el beneficio principal es apertura/tiempo-hasta-primer-uso cuando no se
pide metadata (o se pide más tarde), no una reducción del trabajo total cuando
se carga toda la metadata.
