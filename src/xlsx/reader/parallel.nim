#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Parallel per-sheet streaming reads.
##
## `readSheetsParallel` distributes whole worksheets among workers. Every worker
## opens its own `XlsxReader`, so no reader, tokenizer or shared-string cache is
## shared between threads. The callback is a `nimcall` proc that receives an
## opaque `context` pointer; it must be `gcsafe` and must write only to distinct
## slots when several workers share a result buffer. No GC-managed reference is
## passed to workers: the path is copied into a shared C string and rebuilt
## inside each worker, accumulators use `allocShared` memory and are copied back
## after `joinThreads`. Worker errors are written into fixed-size slots owned by
## the caller, so a worker never allocates memory that the caller later frees.
## `summarizeSheetsParallel` implements that pattern.
##
## Parallel callbacks receive rows only, so these helpers disable the initial
## worksheet metadata pass in their readers. Compile with `--threads:on` to use
## real workers. Without thread support the same API processes the sheets
## sequentially, which keeps the library usable in single-threaded builds.

import stream

when compileOption("threads"):
  import std/[osproc, strutils, typedthreads]

const
  FnvOffset = 14695981039346656037'u64
  FnvPrime = 1099511628211'u64

type
  XlsxParallelError* = object of CatchableError
    ## Raised when a worker fails while reading sheets in parallel.

  XlsxParallelRowProc* = proc(sheetIndex: int, row: XlsxStreamRow,
                            context: pointer) {.gcsafe, nimcall.}
    ## Callback invoked for every streamed row. `context` is the opaque pointer
    ## supplied to `readSheetsParallel`; use it for thread-safe accumulators.

  XlsxSheetSummary* = object
    ## Bounded summary of one worksheet.
    sheetIndex*: int
      ## Zero-based position in workbook order.
    name*: string
      ## Worksheet name.
    rows*: int
      ## Number of streamed rows, including gaps.
    cells*: int
      ## Number of streamed cells, including empty placeholders.
    nonEmpty*: int
      ## Number of cells with a value.
    textLength*: int
      ## Total length of decoded cell values.
    checksum*: uint64
      ## FNV-1a checksum of decoded cell values.

  SummaryCounts = object
    rows, cells, nonEmpty, textLength: int
    checksum: uint64

proc rowOnlyOptions(options: XlsxReaderOptions): XlsxReaderOptions {.inline.} =
  ## Parallel callbacks receive rows only, so the initial metadata pass is
  ## redundant in every worker.
  result = options
  result.readSheetMetadata = false

proc noteValue(item: var SummaryCounts, value: string) {.inline.} =
  inc item.nonEmpty
  inc item.textLength, value.len
  for ch in value:
    item.checksum = item.checksum * FnvPrime xor uint64(ord(ch))

proc resolveThreadCount(requested, sheetCount: int): int =
  ## Return a worker count in `1 .. sheetCount`; `requested <= 0` means auto.
  if sheetCount <= 0:
    return 0
  when compileOption("threads"):
    result = if requested <= 0: countProcessors() else: requested
  else:
    result = 1
  if result < 1:
    result = 1
  if result > sheetCount:
    result = sheetCount

proc summarySheetCount(path: string, options: XlsxReaderOptions): int =
  let reader = openReader(path, options)
  defer: reader.close()
  result = reader.count

when compileOption("threads"):
  const
    MaxErrorLength = 1024

  type
    ErrorSlot = object
      ## Caller-owned storage for one worker error message.
      length: int
      text: array[MaxErrorLength, char]

    ParallelJob = object
      pathZ: cstring
      tempDirZ: cstring
      sharedStrings: XlsxSharedStringMode
      workerIndex: int
      first: int
      step: int
      sheetCount: int
      onRow: XlsxParallelRowProc
      context: pointer
      errors: ptr UncheckedArray[ErrorSlot]

  proc copySharedString(value: string): cstring =
    ## Copy a caller-owned string into shared raw memory for workers.
    let buffer = cast[ptr UncheckedArray[char]](allocShared(value.len + 1))
    if value.len > 0:
      copyMem(buffer, addr value[0], value.len)
    buffer[value.len] = '\0'
    result = cast[cstring](buffer)

  proc storeFailure(slot: ptr ErrorSlot, message: string) =
    ## Copy a worker message into caller-owned memory. With `--mm:orc` on Nim
    ## 2.0.16 `allocShared` uses the calling thread's heap, so memory allocated
    ## here and freed after `joinThreads` would corrupt that heap's free list.
    if message.len == 0 or slot.length != 0:
      return
    let count = min(message.len, MaxErrorLength - 1)
    if count > 0:
      copyMem(addr slot.text[0], addr message[0], count)
    slot.text[count] = '\0'
    slot.length = count

  proc parallelWorker(jobPtr: ptr ParallelJob) {.thread.} =
    # Keep the job as a pointer: copying it would increment and later release
    # GC references that belong to the caller's thread.
    let job = jobPtr
    var failure = ""
    var sheetIndex = job.first
    try:
      if job.pathZ == nil:
        raise newException(XlsxParallelError, "missing worksheet path")
      let
        path = $job.pathZ
      var options = defaultReaderOptions()
      options.readSheetMetadata = false
      options.sharedStrings = job.sharedStrings
      if job.tempDirZ != nil:
        options.tempDir = $job.tempDirZ
      let reader = openReader(path, options)
      defer: reader.close()
      while sheetIndex < job.sheetCount:
        let sheet = reader.sheet(sheetIndex)
        for row in sheet.rows:
          job.onRow(sheetIndex, row, job.context)
        inc sheetIndex, job.step
    except CatchableError as exc:
      failure = "sheet " & $sheetIndex & ": " & exc.msg
    storeFailure(addr job.errors[job.workerIndex], failure)
    # Release the per-thread ORC root array before the worker exits.
    when defined(gcOrc):
      GC_fullCollect()

proc readSheetsParallel*(path: string, onRow: XlsxParallelRowProc,
                         context: pointer = nil,
                         options = defaultReaderOptions(),
                         threadCount = 0) =
  ## Stream every worksheet, distributing whole sheets among `threadCount`
  ## workers. A non-positive `threadCount` uses the number of processors.
  ##
  ## Each worker owns its `XlsxReader`. `onRow` receives the same `context` pointer
  ## in every worker and must not mutate shared state without synchronization;
  ## use `allocShared` storage with one slot per sheet. Worker failures are
  ## joined before `XlsxParallelError` is raised in the caller's thread.
  let rowOptions = rowOnlyOptions(options)
  let sheetCount = summarySheetCount(path, rowOptions)
  let workers = resolveThreadCount(threadCount, sheetCount)
  if workers == 0:
    return

  when compileOption("threads"):
    let
      errorSlots = cast[ptr UncheckedArray[ErrorSlot]](
        allocShared0(workers * sizeof(ErrorSlot)))
      pathZ = copySharedString(path)
    var tempDirZ: cstring = nil
    if rowOptions.tempDir.len > 0:
      tempDirZ = copySharedString(rowOptions.tempDir)
    var threads = newSeq[Thread[ptr ParallelJob]](workers)
    var jobs = newSeq[ptr ParallelJob](workers)
    for workerIndex in 0 ..< workers:
      let jobPtr = cast[ptr ParallelJob](alloc0(sizeof(ParallelJob)))
      jobPtr[] = ParallelJob(
        pathZ: pathZ,
        tempDirZ: tempDirZ,
        sharedStrings: rowOptions.sharedStrings,
        workerIndex: workerIndex,
        first: workerIndex,
        step: workers,
        sheetCount: sheetCount,
        onRow: onRow,
        context: context,
        errors: errorSlots
      )
      jobs[workerIndex] = jobPtr
      createThread(threads[workerIndex], parallelWorker, jobPtr)
    joinThreads(threads)
    for jobPtr in jobs:
      `=destroy`(jobPtr[])
      dealloc(jobPtr)

    var failures: seq[string]
    for index in 0 ..< workers:
      let slot = addr errorSlots[index]
      if slot.length > 0:
        var message = newString(slot.length)
        copyMem(addr message[0], addr slot.text[0], slot.length)
        failures.add message
    deallocShared(errorSlots)
    deallocShared(cast[pointer](pathZ))
    if tempDirZ != nil:
      deallocShared(cast[pointer](tempDirZ))
    if failures.len > 0:
      raise newException(XlsxParallelError,
        "parallel sheet read failed: " & failures.join("; "))
  else:
    try:
      let reader = openReader(path, rowOptions)
      defer: reader.close()
      for sheet in reader.sheets:
        for row in sheet.rows:
          onRow(sheet.index, row, context)
    except CatchableError as exc:
      raise newException(XlsxParallelError,
        "parallel sheet read failed: " & exc.msg)

proc summarizeSheetsParallel*(path: string,
                              options = defaultReaderOptions(),
                              threadCount = 0): seq[XlsxSheetSummary] =
  ## Return one bounded `XlsxSheetSummary` per worksheet, read in parallel.
  ##
  ## The summaries are returned in workbook order. Workers update only numeric
  ## counters in shared memory; names are collected in the caller after join.
  let rowOptions = rowOnlyOptions(options)
  let sheetCount = summarySheetCount(path, rowOptions)
  if sheetCount == 0:
    return

  let counts = cast[ptr UncheckedArray[SummaryCounts]](
    allocShared0(sheetCount * sizeof(SummaryCounts)))
  try:
    for index in 0 ..< sheetCount:
      counts[index].checksum = FnvOffset

    proc collect(sheetIndex: int, row: XlsxStreamRow,
                 context: pointer) {.gcsafe, nimcall.} =
      let slots = cast[ptr UncheckedArray[SummaryCounts]](context)
      inc slots[sheetIndex].rows
      for cell in row.cells:
        inc slots[sheetIndex].cells
        if not cell.isEmpty:
          noteValue(slots[sheetIndex], cell.value)

    readSheetsParallel(path, collect, cast[pointer](counts), rowOptions,
                       threadCount)

    result = newSeq[XlsxSheetSummary](sheetCount)
    let reader = openReader(path, rowOptions)
    defer: reader.close()
    for sheet in reader.sheets:
      let index = sheet.index
      result[index] = XlsxSheetSummary(
        sheetIndex: index,
        name: sheet.name,
        rows: counts[index].rows,
        cells: counts[index].cells,
        nonEmpty: counts[index].nonEmpty,
        textLength: counts[index].textLength,
        checksum: counts[index].checksum
      )
  finally:
    deallocShared(counts)

runnableExamples:
  import xlsx/reader/stream
  for item in summarizeSheetsParallel("examples/files/data.xlsx",
                                      defaultReaderOptions(), 2):
    echo item.name, ": ", item.rows, " rows"
