#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## ZIP writer used by lossless saves.
##
## `addRaw` copies already-compressed bytes from a source archive without
## inflating or recompressing them. `addEntry` compresses new content with
## zippy. Streamed entries use bit 3 of the general-purpose flags and append a
## data descriptor; they can be stored or compressed in independent DEFLATE
## blocks with bounded memory.

import std/[syncio, tables]
when compileOption("threads"):
  import std/osproc
import zippy
import ./zipdeflate
export zipdeflate
import ./zipio
export zipio

const
  flagDataDescriptor = 0x0008'u16
    ## General-purpose bit 3: CRC and sizes follow the entry data.

runnableExamples:
  import std/os
  let temp = getTempDir() / "xl-zipwriter-example.zip"
  let writer = openZipWriter(temp)
  writer.addEntry("hello.txt", "hello world")
  var streamed = writer.beginEntry("streamed.txt")
  streamed.writeChunk("stream")
  streamed.writeChunk("ed")
  streamed.finishEntry()
  writer.close()
  let archive = openZip(temp)
  doAssert archive.readEntry("hello.txt") == "hello world"
  doAssert archive.readEntry("streamed.txt") == "streamed"
  archive.close()
  removeFile(temp)

type
  XlsxZipWriter* = ref object
    file: File
    path: string
    offsets: Table[string, uint32]
    names: seq[string]
    crcValues: seq[uint32]
    compSizes: seq[uint32]
    uncompSizes: seq[uint32]
    methods: seq[uint16]
    flags: seq[uint16]
    localOffsets: seq[uint32]
    closed: bool

  XlsxZipStreamEntry* = object
    ## An open stored ZIP entry whose content is written in bounded chunks.
    ##
    ## The local header uses bit 3 of the general-purpose flags, so sizes and
    ## CRC are written in a data descriptor when `finishEntry` is called.
    writer: XlsxZipWriter
    name: string
    offset: uint32
    crc: XlsxCrc32
    size: int
    finished: bool

  XlsxZipDeflateSlot = object
    input: ptr uint8
    inputLen, capacity, outputLen: int
    output: ptr UncheckedArray[uint8]
    error: ptr char

  XlsxZipDeflateJob = object
    slot: ptr XlsxZipDeflateSlot
    level: int
    final: bool

  XlsxZipDeflateEntry* = object
    ## An open deflated ZIP entry written in bounded, independently compressed
    ## blocks. Blocks are compressed by a small worker pool and emitted in
    ## input order, so peak memory is O(workers × block size).
    writer: XlsxZipWriter
    name: string
    offset: uint32
    crc: XlsxCrc32
    size, compressedSize: int
    level, blockSize, workerCount: int
    blocks: seq[string]
    lengths: seq[int]
    capacities: seq[int]
    outputs: seq[ptr UncheckedArray[uint8]]
    slots: seq[XlsxZipDeflateSlot]
    jobs: seq[ptr XlsxZipDeflateJob]
    active: int
    finished: bool

proc put16(value: uint16): string =
  result = newString(2)
  result[0] = char(value and 0xff'u16)
  result[1] = char((value shr 8) and 0xff'u16)

proc put32(value: uint32): string =
  result = newString(4)
  for i in 0 ..< 4:
    result[i] = char((value shr (8 * i)) and 0xff'u32)

proc checked32(value: int, what: string): uint32 =
  if value < 0 or value > int(high(uint32)):
    raise newException(XlsxZipLimitError,
      what & " does not fit in a classic ZIP entry; ZIP64 writing is not implemented")
  uint32(value)

proc openZipWriter*(path: string): XlsxZipWriter =
  ## Create or truncate `path` and start a new ZIP archive.
  result = XlsxZipWriter(path: path)
  try:
    result.file = syncio.open(path, fmWrite)
  except IOError as ex:
    raise newException(XlsxZipLimitError, "cannot create ZIP file: " & ex.msg)

proc writeLocalHeader(writer: XlsxZipWriter, name: string, compression: uint16,
                      crc, compressedSize, uncompressedSize: uint32,
                      flags: uint16 = 0'u16) =
  var header = ""
  header.add put32(0x04034b50'u32)
  header.add put16(20'u16) # version needed
  header.add put16(flags)
  header.add put16(compression)
  header.add put16(0'u16) # time
  header.add put16(0'u16) # date
  header.add put32(crc)
  header.add put32(compressedSize)
  header.add put32(uncompressedSize)
  header.add put16(uint16(name.len))
  header.add put16(0'u16) # extra length
  header.add name
  writer.file.write(header)

proc register(writer: XlsxZipWriter, name: string, compression: uint16,
              crc: uint32, compressedSize, uncompressedSize: int,
              offset: uint32, flags: uint16 = 0'u16) =
  if name.len == 0:
    raise newException(XlsxZipFormatError, "ZIP entry has an empty name")
  if name in writer.offsets:
    raise newException(XlsxZipFormatError, "duplicate ZIP entry: " & name)
  writer.offsets[name] = offset
  writer.names.add name
  writer.crcValues.add crc
  writer.compSizes.add checked32(compressedSize, "compressed size")
  writer.uncompSizes.add checked32(uncompressedSize, "uncompressed size")
  writer.methods.add compression
  writer.flags.add flags
  writer.localOffsets.add offset

proc addRaw*(writer: XlsxZipWriter, name: string, raw: XlsxZipRawData,
             crc: uint32, uncompressedSize: int) =
  ## Copy an entry's compressed bytes verbatim from a source archive.
  if writer.closed:
    raise newException(XlsxZipFormatError, "ZIP writer is closed")
  let offset = uint32(writer.file.getFilePos())
  writer.writeLocalHeader(name,
    (if raw.len == uncompressedSize: 0'u16 else: 8'u16),
    crc, checked32(raw.len, "compressed size"),
    checked32(uncompressedSize, "uncompressed size"))
  if raw.len > 0:
    discard writer.file.writeBuffer(raw.data, raw.len)
  writer.register(name,
    (if raw.len == uncompressedSize: 0'u16 else: 8'u16),
    crc, raw.len, uncompressedSize, offset)

proc addEntry*(writer: XlsxZipWriter, name, content: string,
               level = DefaultCompression, stored = false) =
  ## Add `content` as a stored or deflated entry.
  if writer.closed:
    raise newException(XlsxZipFormatError, "ZIP writer is closed")
  let compression = if stored: 0'u16 else: 8'u16
  let payload = if stored: content else: compress(content, level, dfDeflate)
  let offset = uint32(writer.file.getFilePos())
  writer.writeLocalHeader(name, compression, zipCrc32(content),
    checked32(payload.len, "compressed size"),
    checked32(content.len, "uncompressed size"))
  if payload.len > 0:
    discard writer.file.writeBuffer(cast[pointer](payload[0].addr), payload.len)
  writer.register(name, compression, zipCrc32(content), payload.len, content.len, offset)

proc beginEntry*(writer: XlsxZipWriter, name: string): XlsxZipStreamEntry =
  ## Start a stored ZIP entry whose bytes will be supplied by `writeChunk`.
  ##
  ## The local header carries bit 3, so the final CRC and sizes are written in
  ## a data descriptor by `finishEntry`. This is the constant-memory path used
  ## by the streaming worksheet writer.
  if writer.closed:
    raise newException(XlsxZipFormatError, "ZIP writer is closed")
  if name.len == 0:
    raise newException(XlsxZipFormatError, "ZIP entry has an empty name")
  if name in writer.offsets:
    raise newException(XlsxZipFormatError, "duplicate ZIP entry: " & name)
  let offset = uint32(writer.file.getFilePos())
  writer.writeLocalHeader(name, 0'u16, 0'u32, 0'u32, 0'u32,
                          flagDataDescriptor)
  result = XlsxZipStreamEntry(writer: writer, name: name, offset: offset,
                            crc: initXlCrc32())

proc runDeflateJob(job: ptr XlsxZipDeflateJob) =
  let slot = job.slot
  try:
    let payload =
      if job.final:
        finalBlock(slot.input, slot.inputLen, job.level)
      else:
        nonFinalBlock(slot.input, slot.inputLen, job.level)
    if payload.len > slot.capacity:
      raise newException(XlsxZipLimitError,
        "DEFLATE block exceeds its shared output buffer")
    copyMem(slot.output[0].addr, payload[0].addr, payload.len)
    slot.outputLen = payload.len
  except CatchableError as exc:
    let message = exc.msg & '\0'
    slot.error = cast[ptr char](allocShared0(message.len))
    copyMem(slot.error, message[0].addr, message.len)

when compileOption("threads"):
  proc deflateWorker(job: ptr XlsxZipDeflateJob) {.thread.} =
    runDeflateJob(job)
    # Nim's ORC cycle collector keeps a per-thread root array. It is not
    # released when a thread exits, so flush it here to keep the worker
    # leak-free under memory checkers.
    when defined(gcOrc):
      GC_fullCollect()

proc beginDeflatedEntry*(writer: XlsxZipWriter, name: string,
                         level = DefaultDeflateLevel,
                         blockSize = DefaultDeflateBlockSize,
                         threadCount = 0): XlsxZipDeflateEntry =
  ## Start a deflated ZIP entry whose bytes are supplied by `writeChunk`.
  ##
  ## Independent blocks of `blockSize` bytes are compressed by up to
  ## `threadCount` workers and emitted in input order. A non-positive
  ## `threadCount` selects up to eight workers in threaded builds and one in
  ## builds without thread support.
  if writer.closed:
    raise newException(XlsxZipFormatError, "ZIP writer is closed")
  if name.len == 0:
    raise newException(XlsxZipFormatError, "ZIP entry has an empty name")
  if name in writer.offsets:
    raise newException(XlsxZipFormatError, "duplicate ZIP entry: " & name)
  if blockSize <= 0 or blockSize > high(int) div 4:
    raise newException(XlsxZipLimitError, "invalid DEFLATE block size")
  if level < -2 or level > 9:
    raise newException(XlsxZipFormatError, "invalid DEFLATE compression level")
  let workers =
    if threadCount > 0: threadCount
    else:
      when compileOption("threads"): min(countProcessors(), 8)
      else: 1
  if workers <= 0:
    raise newException(XlsxZipLimitError, "invalid DEFLATE worker count")

  let offset = uint32(writer.file.getFilePos())
  writer.writeLocalHeader(name, 8'u16, 0'u32, 0'u32, 0'u32,
                          flagDataDescriptor)
  result = XlsxZipDeflateEntry(
    writer: writer, name: name, offset: offset, crc: initXlCrc32(),
    level: level, blockSize: blockSize, workerCount: workers,
    active: 0)
  result.slots = newSeq[XlsxZipDeflateSlot](workers)
  for i in 0 ..< workers:
    let capacity = blockSize * 2 + 1024
    result.blocks.add newString(blockSize)
    result.lengths.add 0
    result.capacities.add capacity
    result.outputs.add cast[ptr UncheckedArray[uint8]](allocShared0(capacity))
    result.slots[i] = XlsxZipDeflateSlot(capacity: capacity,
      output: result.outputs[^1])
    let job = cast[ptr XlsxZipDeflateJob](allocShared0(sizeof(XlsxZipDeflateJob)))
    job[] = XlsxZipDeflateJob(slot: addr result.slots[i], level: level)
    result.jobs.add job

proc submitDeflateBatch(entry: var XlsxZipDeflateEntry, finalBatch: bool) =
  let count = entry.active
  if count == 0:
    if finalBatch:
      let empty = EmptyFinalBlock
      discard entry.writer.file.writeBuffer(
        cast[pointer](empty[0].addr), empty.len)
      inc entry.compressedSize, empty.len
    return

  for i in 0 ..< count:
    entry.slots[i].input = cast[ptr uint8](entry.blocks[i][0].addr)
    entry.slots[i].inputLen = entry.lengths[i]
    entry.slots[i].outputLen = 0
    entry.slots[i].error = nil
    entry.jobs[i].final = finalBatch and i == count - 1

  when compileOption("threads"):
    if count == 1:
      runDeflateJob(entry.jobs[0])
    else:
      var threads = newSeq[Thread[ptr XlsxZipDeflateJob]](count)
      for i in 0 ..< count:
        createThread(threads[i], deflateWorker, entry.jobs[i])
      joinThreads(threads)
  else:
    for i in 0 ..< count:
      runDeflateJob(entry.jobs[i])

  var failure = ""
  for i in 0 ..< count:
    if entry.slots[i].error != nil:
      if failure.len == 0:
        failure = $cast[cstring](entry.slots[i].error)
      deallocShared(entry.slots[i].error)
      entry.slots[i].error = nil
  if failure.len > 0:
    raise newException(XlsxZipFormatError,
      "parallel DEFLATE failed: " & failure)

  for i in 0 ..< count:
    let length = entry.slots[i].outputLen
    if length > 0:
      discard entry.writer.file.writeBuffer(
        cast[pointer](entry.slots[i].output[0].addr), length)
    inc entry.compressedSize, length
    entry.lengths[i] = 0
  entry.active = 0

proc writeChunk*(entry: var XlsxZipDeflateEntry, chunk: string) =
  ## Append one bounded chunk to an open deflated entry.
  if entry.finished or entry.writer.closed:
    raise newException(XlsxZipFormatError, "streamed ZIP entry is closed")
  var pos = 0
  while pos < chunk.len:
    if entry.active == 0:
      entry.active = 1
    let index = entry.active - 1
    let offset = entry.lengths[index]
    let take = min(entry.blockSize - offset, chunk.len - pos)
    copyMem(entry.blocks[index][offset].addr, chunk[pos].addr, take)
    entry.crc.update(chunk[pos ..< pos + take])
    inc entry.size, take
    inc entry.lengths[index], take
    inc pos, take
    if entry.lengths[index] == entry.blockSize:
      if entry.active == entry.workerCount:
        submitDeflateBatch(entry, false)
      else:
        inc entry.active

proc releaseDeflatedEntry(entry: var XlsxZipDeflateEntry) =
  for output in entry.outputs:
    deallocShared(output)
  for job in entry.jobs:
    deallocShared(job)
  entry.outputs.setLen(0)
  entry.jobs.setLen(0)

proc abort*(entry: var XlsxZipDeflateEntry) =
  ## Release the worker buffers without writing a data descriptor.
  if not entry.finished:
    releaseDeflatedEntry(entry)
    entry.finished = true

proc finishEntry*(entry: var XlsxZipDeflateEntry) =
  ## Flush the DEFLATE stream, write the data descriptor and register the part.
  if entry.finished or entry.writer.closed:
    raise newException(XlsxZipFormatError, "streamed ZIP entry is closed")
  submitDeflateBatch(entry, true)
  let
    crc = entry.crc.value()
    size = checked32(entry.size, "streamed ZIP entry size")
    compressedSize = checked32(entry.compressedSize,
                               "streamed DEFLATE entry size")
  var descriptor = ""
  descriptor.add put32(0x08074b50'u32)
  descriptor.add put32(crc)
  descriptor.add put32(compressedSize)
  descriptor.add put32(size)
  entry.writer.file.write(descriptor)
  entry.writer.register(entry.name, 8'u16, crc, entry.compressedSize,
                        entry.size, entry.offset, flagDataDescriptor)
  releaseDeflatedEntry(entry)
  entry.finished = true

proc writeChunk*(entry: var XlsxZipStreamEntry, chunk: string) =
  ## Append one bounded chunk to an open streamed entry.
  if entry.finished or entry.writer.closed:
    raise newException(XlsxZipFormatError, "streamed ZIP entry is closed")
  if chunk.len == 0:
    return
  entry.crc.update(chunk)
  entry.size += chunk.len
  discard entry.writer.file.writeBuffer(cast[pointer](chunk[0].addr), chunk.len)

proc finishEntry*(entry: var XlsxZipStreamEntry) =
  ## Write the data descriptor and register the completed entry.
  if entry.finished or entry.writer.closed:
    raise newException(XlsxZipFormatError, "streamed ZIP entry is closed")
  let
    crc = entry.crc.value()
    size = checked32(entry.size, "streamed ZIP entry size")
  var descriptor = ""
  descriptor.add put32(0x08074b50'u32)
  descriptor.add put32(crc)
  descriptor.add put32(size)
  descriptor.add put32(size)
  entry.writer.file.write(descriptor)
  entry.writer.register(entry.name, 0'u16, crc, entry.size, entry.size,
                        entry.offset, flagDataDescriptor)
  entry.finished = true

proc abort*(writer: XlsxZipWriter) =
  ## Close the output file without writing a central directory.
  if not writer.closed:
    writer.file.close()
    writer.closed = true

proc close*(writer: XlsxZipWriter) =
  ## Flush the central directory and close the output file.
  if writer.closed:
    return
  let centralStart = uint32(writer.file.getFilePos())
  for i, name in writer.names:
    var header = ""
    header.add put32(0x02014b50'u32)
    header.add put16(20'u16) # version made by
    header.add put16(20'u16) # version needed
    header.add put16(writer.flags[i])
    header.add put16(writer.methods[i])
    header.add put16(0'u16) # time
    header.add put16(0'u16) # date
    header.add put32(writer.crcValues[i])
    header.add put32(writer.compSizes[i])
    header.add put32(writer.uncompSizes[i])
    header.add put16(uint16(name.len))
    header.add put16(0'u16) # extra length
    header.add put16(0'u16) # comment length
    header.add put16(0'u16) # disk number
    header.add put16(0'u16) # internal attributes
    header.add put32(0'u32) # external attributes
    header.add put32(writer.localOffsets[i])
    header.add name
    writer.file.write(header)
  let centralSize = uint32(writer.file.getFilePos()) - centralStart
  var eocd = ""
  eocd.add put32(0x06054b50'u32)
  eocd.add put16(0'u16)
  eocd.add put16(0'u16)
  eocd.add put16(uint16(writer.names.len))
  eocd.add put16(uint16(writer.names.len))
  eocd.add put32(centralSize)
  eocd.add put32(centralStart)
  eocd.add put16(0'u16)
  writer.file.write(eocd)
  writer.file.close()
  writer.closed = true
