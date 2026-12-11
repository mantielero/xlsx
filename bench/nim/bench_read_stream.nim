## Benchmark: compare openWorkbook (DOM/editor) vs openReader (streaming).
## Measures open/init, full iteration, and close separately. Both paths
## consume all sheets/rows/cells and compute equivalent checksums.

import std/[cmdline, math, monotimes, strutils, times]
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/core/value
import ../../src/xlsx/reader

type Stats = object
  count: int64
  numberSum: float
  textLength: int64
  errors: int64
  rows: int64

proc elapsedMs(start: MonoTime): float =
  (getMonoTime() - start).inNanoseconds.float / 1_000_000.0

proc benchWorkbook(path: string): (Stats, float, float, float) =
  let t0 = getMonoTime()
  let workbook = openWorkbook(path)
  let openMs = elapsedMs(t0)
  var s: Stats
  let t1 = getMonoTime()
  for si in 1 .. workbook.sheetCount:
    let sheet = workbook[si]
    let (maxRow, maxCol) = sheet.usedBounds
    for row in 1 .. maxRow:
      var rowSeen = false
      for col in 1 .. maxCol:
        let v = sheet[row, col].value
        if v.isEmpty:
          continue
        rowSeen = true
        inc s.count
        case v.kind
        of xvkNumber, xvkDate:
          s.numberSum += v.asFloat
        of xvkBoolean:
          s.textLength += (if v.asBool: 4 else: 5)
        of xvkError:
          inc s.errors
          s.textLength += v.asString.len
        of xvkText:
          s.textLength += v.asString.len
        of xvkEmpty:
          discard
      if rowSeen:
        inc s.rows
  let iterMs = elapsedMs(t1)
  let t2 = getMonoTime()
  workbook.close()
  let closeMs = elapsedMs(t2)
  result = (s, openMs, iterMs, closeMs)

proc benchStream(path: string, mode: XlsxSharedStringMode): (Stats, float, float, float) =
  let t0 = getMonoTime()
  let reader = openReader(path, XlsxReaderOptions(sharedStrings: mode))
  let openMs = elapsedMs(t0)
  var s: Stats
  let t1 = getMonoTime()
  for sheet in reader.sheets:
    for row in sheet.rows:
      var rowSeen = false
      for cell in row.cells:
        if cell.isEmpty:
          continue
        rowSeen = true
        inc s.count
        case cell.kind
        of sctNumber, sctDate:
          try:
            s.numberSum += parseFloat(cell.value)
          except ValueError:
            inc s.errors
            s.textLength += cell.value.len
        of sctBoolean:
          s.textLength += cell.value.len
        of sctError:
          inc s.errors
          s.textLength += cell.value.len
        else:
          s.textLength += cell.value.len
      if rowSeen:
        inc s.rows
  let iterMs = elapsedMs(t1)
  let t2 = getMonoTime()
  reader.close()
  let closeMs = elapsedMs(t2)
  result = (s, openMs, iterMs, closeMs)

proc printStats(name: string, s: Stats, openMs, iterMs, closeMs: float) =
  let total = openMs + iterMs + closeMs
  echo name, ": total=", total.formatFloat(ffDecimal, 3), "ms",
    " open=", openMs.formatFloat(ffDecimal, 3), "ms",
    " iter=", iterMs.formatFloat(ffDecimal, 3), "ms",
    " close=", closeMs.formatFloat(ffDecimal, 3), "ms",
    " rows=", s.rows, " count=", s.count,
    " number_sum=", s.numberSum.formatFloat(ffDecimal, 6),
    " text_length=", s.textLength, " errors=", s.errors

proc main() =
  if paramCount() < 1:
    quit "usage: bench_read_stream FILE.xlsx [mode]"
  let path = paramStr(1)
  let modeStr = if paramCount() >= 2: paramStr(2) else: "all"
  let repeats = if paramCount() >= 3: parseInt(paramStr(3)) else: 3

  for i in 1 .. repeats:
    echo "--- run ", i, " ---"
    if modeStr in ["all", "workbook"]:
      let (s, o, it, c) = benchWorkbook(path)
      printStats("workbook", s, o, it, c)
    if modeStr in ["all", "stream", "memory"]:
      let (s, o, it, c) = benchStream(path, ssmMemory)
      printStats("stream.memory", s, o, it, c)
    if modeStr in ["all", "lazy"]:
      let (s, o, it, c) = benchStream(path, ssmLazy)
      printStats("stream.lazy", s, o, it, c)
    if modeStr in ["all", "mmap"]:
      let (s, o, it, c) = benchStream(path, ssmMmap)
      printStats("stream.mmap", s, o, it, c)

main()
