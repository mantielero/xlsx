## Integration tests for Phase 2, task 2.7: parallel per-sheet reading.
##
## The parallel API must produce exactly the same rows as the sequential reader
## for every worksheet, both with and without `--threads:on`. Tests also check
## the ready-made bounded summary and that worker failures are propagated to
## the caller only after all workers have been joined. Accumulators live in
## shared raw memory; no GC-managed reference is passed to workers.

import std/[os, strutils]
import ../../src/xlsx/reader

const
  Fixture = "tests/fixtures/openpyxl/hidden_sheets.xlsx"
  FnvOffset = 14695981039346656037'u64
  FnvPrime = 1099511628211'u64

type Counters = object
  rows: int
  checksum: uint64

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc sheetCount(path: string): int =
  let reader = openReader(path)
  defer: reader.close()
  result = reader.count

proc rowLine(sheetIndex: int, row: XlsxStreamRow): string =
  result = $sheetIndex & ":" & $row.index
  for cell in row.cells:
    result.add ";" & cell.reference & "=" & $cell.kind & ":" & cell.value

proc noteLine(item: var Counters, line: string) =
  for ch in line:
    item.checksum = item.checksum * FnvPrime xor uint64(ord(ch))

proc collectSequential(path: string): seq[Counters] =
  let reader = openReader(path)
  defer: reader.close()
  result = newSeq[Counters](reader.count)
  for item in result.mitems:
    item.checksum = FnvOffset
  for sheet in reader.sheets:
    for row in sheet.rows:
      inc result[sheet.index].rows
      noteLine(result[sheet.index], rowLine(sheet.index, row))

proc collectParallel(path: string, threads: int,
                     options = defaultReaderOptions()): seq[Counters] =
  let count = sheetCount(path)
  let slots = cast[ptr UncheckedArray[Counters]](
    allocShared0(count * sizeof(Counters)))
  try:
    for index in 0 ..< count:
      slots[index].checksum = FnvOffset

    proc collect(sheetIndex: int, row: XlsxStreamRow,
                 context: pointer) {.gcsafe, nimcall.} =
      let items = cast[ptr UncheckedArray[Counters]](context)
      inc items[sheetIndex].rows
      noteLine(items[sheetIndex], rowLine(sheetIndex, row))

    readSheetsParallel(path, collect, cast[pointer](slots), options, threads)
    result = newSeq[Counters](count)
    for index in 0 ..< count:
      result[index] = slots[index]
  finally:
    deallocShared(slots)

proc testRowsMatch(root: string, threads: int) =
  let path = root / Fixture
  let expected = collectSequential(path)
  doAssert expected.len == 3, "fixture should contain three worksheets"
  for item in expected:
    doAssert item.rows > 0, "fixture worksheets should contain rows"
  let actual = collectParallel(path, threads)
  for index, item in actual:
    doAssert item.rows == expected[index].rows,
      "row count differs from sequential with " & $threads & " workers"
    doAssert item.checksum == expected[index].checksum,
      "row checksum differs from sequential with " & $threads & " workers"

proc testRowsWithMmapTempDir(root: string) =
  let path = root / Fixture
  var options = defaultReaderOptions()
  options.sharedStrings = ssmMmap
  options.tempDir = getTempDir()
  let expected = collectSequential(path)
  let actual = collectParallel(path, 3, options)
  for index, item in actual:
    doAssert item.rows == expected[index].rows,
      "mmap temp directory changed the row count on sheet " & $index
    doAssert item.checksum == expected[index].checksum,
      "mmap temp directory changed the checksum on sheet " & $index

proc testSummary(root: string) =
  let path = root / Fixture
  let expected = collectSequential(path)
  let items = summarizeSheetsParallel(path, defaultReaderOptions(), 3)
  doAssert items.len == expected.len
  for index, item in items:
    doAssert item.sheetIndex == index
    doAssert item.name.len > 0
    doAssert item.rows == expected[index].rows
    doAssert item.cells > 0
    doAssert item.nonEmpty > 0
    doAssert item.checksum != 0'u64

proc testWorkerError(root: string) =
  proc fail(sheetIndex: int, row: XlsxStreamRow,
            context: pointer) {.gcsafe, nimcall.} =
    if sheetIndex == 1:
      raise newException(ValueError, "callback failed on sheet " & $sheetIndex)

  var options = defaultReaderOptions()
  options.tempDir = getTempDir()
  # Repeat the error path so a race in the shared error slot or in the
  # caller-owned strings copied into workers is exercised reliably.
  for iteration in 0 ..< 25:
    var raised = false
    try:
      readSheetsParallel(root / Fixture, fail, nil, options, 3)
    except XlsxParallelError as exc:
      raised = true
      doAssert "callback failed on sheet 1" in exc.msg
      doAssert "sheet 1" in exc.msg
    doAssert raised, "worker failures must reach the caller on iteration " &
      $iteration

proc testLongWorkerError(root: string) =
  # Error messages longer than the fixed shared slot must be truncated without
  # crossing the join boundary with worker-owned allocations.
  proc fail(sheetIndex: int, row: XlsxStreamRow,
            context: pointer) {.gcsafe, nimcall.} =
    if sheetIndex == 1:
      raise newException(ValueError, "callback failed: " & "x".repeat(4096))

  var raised = false
  try:
    readSheetsParallel(root / Fixture, fail, nil, defaultReaderOptions(), 3)
  except XlsxParallelError as exc:
    raised = true
    doAssert "callback failed:" in exc.msg
    doAssert exc.msg.len > 1000, "long worker errors must be preserved"
  doAssert raised, "long worker failures must reach the caller"

when isMainModule:
  let root = repoRoot()
  testRowsMatch(root, 1)
  testRowsMatch(root, 3)
  testRowsMatch(root, 16)
  testRowsWithMmapTempDir(root)
  testSummary(root)
  testWorkerError(root)
  testLongWorkerError(root)
  echo "tests/integration/tparallel.nim: OK"
