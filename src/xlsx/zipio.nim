#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Streaming ZIP reader for OOXML packages.
##
## The archive is opened with `std/memfiles`, so neither the compressed data
## nor the central directory is copied into a `string`. Entries are inflated on
## demand into a caller-provided buffer with a fixed 32 KiB history window.
## `readEntry` is a convenience wrapper for small parts; streaming callers
## should use `openEntry` and `read`.

import std/[memfiles, strutils, tables, unicode]
export memfiles

runnableExamples:
  import std/os
  let archive = openZip("examples/files/data.xlsx")
  doAssert archive.hasEntry("[Content_Types].xml")
  let contentTypes = archive.readEntry("[Content_Types].xml")
  doAssert contentTypes.len > 0
  archive.close()
  var crc = initXlCrc32()
  crc.update("hello ")
  crc.update("world")
  doAssert crc.value() == zipCrc32("hello world")

type
  XlsxZipError* = object of CatchableError
    ## Base error for malformed or unsupported ZIP input.

  XlsxZipFormatError* = object of XlsxZipError
    ## The ZIP structure violates the format or an entry is corrupt.

  XlsxZipLimitError* = object of XlsxZipError
    ## A security limit configured in `XlsxZipLimits` was exceeded.

  XlsxZipLimits* = object
    ## Conservative limits applied while parsing and inflating an archive.
    maxEntries*: int = 100_000
    maxNameLen*: int = 4096
    maxEntryUncompressed*: int64 = 1'i64 shl 30
    maxTotalUncompressed*: int64 = 4'i64 shl 30
    maxCompressionRatio*: int = 1000

  XlsxZipMethod* = enum
    ## Compression methods supported by this reader.
    zmStored
    zmDeflate

  XlsxZipEntryKind* = enum
    ## Whether a central-directory record represents a file or a directory.
    zkFile
    zkDirectory

  XlsxZipEntry* = object
    ## Metadata of one central-directory record.
    name*: string
    kind*: XlsxZipEntryKind
    flags*: uint16
    compression*: XlsxZipMethod
    crc32*: uint32
    compressedSize*: int
    uncompressedSize*: int
    localHeaderOffset*: int

  XlsxZipRawData* = object
    ## Borrowed view of an entry's compressed bytes in the memory mapping.
    ## The pointer is valid until `close` is called on the archive.
    data*: ptr UncheckedArray[byte]
    len*: int

  XlsxZipArchive* = ref object
    memFile: MemFile
    data: ptr UncheckedArray[byte]
    size: int
    entries: seq[XlsxZipEntry]
    byName: Table[string, int]

  Crc32State = object
    value: uint32
    pending: array[8, byte]
    pendingLen: int

  XlsxCrc32* = object
    ## Incremental CRC32 state used by streaming ZIP writers.
    state: Crc32State

  Huffman = object
    counts: array[0..15, uint16]
    firstCode: array[0..15, uint32]
    firstIndex: array[0..15, uint16]
    symbols: seq[uint16]

  XlsxZipReader* = ref object
    archive: XlsxZipArchive
    entry: XlsxZipEntry
    dataPos: int
    dataEnd: int
    bitBuf: uint64
    bitCount: int
    finalBlock: bool
    blockStarted: bool
    storedRemaining: int
    copyRemaining: int
    copyDistance: int
    litTree: Huffman
    distTree: Huffman
    window: array[32 * 1024, byte]
    outPos: int
    produced: int
    crc: Crc32State
    finished: bool

const
  localHeaderSignature = 0x04034b50'u32
  centralHeaderSignature = 0x02014b50'u32
  endOfCentralDirSignature = 0x06054b50'u32
  zip64EndOfCentralDirSignature = 0x06064b50'u32
  zip64LocatorSignature = 0x07064b50'u32
  zip64ExtraId = 0x0001'u16
  flagUtf8 = 0x0800'u16
  maxCommentLen = 65535

  lengthBase = [
    3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51,
    59, 67, 83, 99, 115, 131, 163, 195, 227, 258
  ]
  lengthExtra = [
    0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4,
    4, 5, 5, 5, 5, 0
  ]
  distanceBase = [
    1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385,
    513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577
  ]
  distanceExtra = [
    0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9,
    10, 10, 11, 11, 12, 12, 13, 13
  ]
  codeLengthOrder = [
    16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15
  ]

  crcTables = block:
    var
      tables: array[8, array[256, uint32]]
      c: uint32
    for i in 0'u32 ..< 256:
      c = i
      for _ in 0 ..< 8:
        c = (c shr 1) xor ((c and 1) * 0xedb88320'u32)
      tables[0][i] = c
    for i in 0 ..< 256:
      tables[1][i] = (tables[0][i] shr 8) xor tables[0][tables[0][i] and 255]
      tables[2][i] = (tables[1][i] shr 8) xor tables[0][tables[1][i] and 255]
      tables[3][i] = (tables[2][i] shr 8) xor tables[0][tables[2][i] and 255]
      tables[4][i] = (tables[3][i] shr 8) xor tables[0][tables[3][i] and 255]
      tables[5][i] = (tables[4][i] shr 8) xor tables[0][tables[4][i] and 255]
      tables[6][i] = (tables[5][i] shr 8) xor tables[0][tables[5][i] and 255]
      tables[7][i] = (tables[6][i] shr 8) xor tables[0][tables[6][i] and 255]
    tables

proc defaultZipLimits*(): XlsxZipLimits {.inline.} = XlsxZipLimits()

proc failFormat(message: string) {.noreturn.} =
  raise newException(XlsxZipFormatError, message)

proc failLimit(message: string) {.noreturn.} =
  raise newException(XlsxZipLimitError, message)

proc requireRange(size, pos, count: int, what: string) {.inline.} =
  if pos < 0 or count < 0 or pos > size - count:
    failFormat("ZIP " & what & " is outside the archive")

proc read16(data: ptr UncheckedArray[byte], pos: int): uint16 {.inline.} =
  uint16(data[pos]) or (uint16(data[pos + 1]) shl 8)

proc read32(data: ptr UncheckedArray[byte], pos: int): uint32 {.inline.} =
  uint32(data[pos]) or (uint32(data[pos + 1]) shl 8) or
    (uint32(data[pos + 2]) shl 16) or (uint32(data[pos + 3]) shl 24)

proc read64(data: ptr UncheckedArray[byte], pos: int): uint64 {.inline.} =
  uint64(read32(data, pos)) or (uint64(read32(data, pos + 4)) shl 32)

proc toIntChecked(value: uint64, what: string): int =
  if value > uint64(high(int)):
    failFormat("ZIP " & what & " does not fit into an int")
  int(value)

proc updateCrc(state: var Crc32State, data: ptr UncheckedArray[byte], len: int) =
  var
    crc = state.value
    i = 0
  while i + 8 <= len:
    let
      one = read32(data, i) xor crc
      two = read32(data, i + 4)
    crc =
      crcTables[7][one and 255] xor
      crcTables[6][(one shr 8) and 255] xor
      crcTables[5][(one shr 16) and 255] xor
      crcTables[4][one shr 24] xor
      crcTables[3][two and 255] xor
      crcTables[2][(two shr 8) and 255] xor
      crcTables[1][(two shr 16) and 255] xor
      crcTables[0][two shr 24]
    i += 8
  while i < len:
    crc = crcTables[0][(crc xor uint32(data[i])) and 255] xor (crc shr 8)
    inc i
  state.value = crc

proc flushCrc(state: var Crc32State) =
  if state.pendingLen > 0:
    state.updateCrc(cast[ptr UncheckedArray[byte]](state.pending[0].addr),
                    state.pendingLen)
    state.pendingLen = 0

proc finalCrc(state: var Crc32State): uint32 =
  state.flushCrc()
  not state.value

proc initCrc(): Crc32State = Crc32State(value: 0xffffffff'u32)

proc appendCrcByte(state: var Crc32State, b: byte) =
  state.pending[state.pendingLen] = b
  inc state.pendingLen
  if state.pendingLen == state.pending.len:
    state.flushCrc()

proc normalizeName(raw: string, flags: uint16, limits: XlsxZipLimits): string =
  if raw.len == 0:
    failFormat("ZIP entry has an empty name")
  if raw.len > limits.maxNameLen:
    failLimit("ZIP entry name is longer than the configured limit")
  for c in raw:
    let b = byte(c)
    if b < 0x20 or b == 0x7f:
      failFormat("ZIP entry name contains a control character")

  if (flags and flagUtf8) != 0:
    if validateUtf8(raw) != -1:
      failFormat("ZIP entry name is not valid UTF-8")
  else:
    for c in raw:
      if byte(c) > 0x7f:
        failFormat("non-ASCII ZIP entry name requires the UTF-8 flag")

  result = newString(raw.len)
  for i, c in raw:
    result[i] = (if c == '\\': '/' else: c).char

  if result[0] == '/' or result.startsWith("//"):
    failFormat("absolute ZIP entry path is not allowed")
  if result.len >= 2 and result[1] == ':':
    failFormat("drive-qualified ZIP entry path is not allowed")

  var segmentStart = 0
  for i in 0 .. result.len:
    if i == result.len or result[i] == '/':
      let segment = result[segmentStart ..< i]
      if segment == ".." or segment == ".":
        failFormat("relative ZIP entry path is not allowed")
      segmentStart = i + 1

proc findEndOfCentralDir(data: ptr UncheckedArray[byte], size: int): int =
  if size < 22:
    failFormat("ZIP archive is too small")
  let searchStart = max(0, size - (maxCommentLen + 22))
  for pos in countdown(size - 22, searchStart):
    if read32(data, pos) == endOfCentralDirSignature:
      let commentLen = int(read16(data, pos + 20))
      if pos + 22 + commentLen == size:
        return pos
  failFormat("end of central directory not found")

proc parseExtra64(data: ptr UncheckedArray[byte], extraPos, extraEnd: int,
                  uncompressedSize, compressedSize, localOffset: var int) =
  var pos = extraPos
  while pos + 4 <= extraEnd:
    let
      id = read16(data, pos)
      len = int(read16(data, pos + 2))
    if pos + 4 + len > extraEnd:
      failFormat("invalid ZIP extra field length")
    if id == zip64ExtraId:
      var fieldPos = pos + 4
      let fieldEnd = fieldPos + len
      if uncompressedSize == 0xffffffff.int:
        requireRange(fieldEnd, fieldPos, 8, "ZIP64 uncompressed size")
        uncompressedSize = toIntChecked(read64(data, fieldPos), "uncompressed size")
        fieldPos += 8
      if compressedSize == 0xffffffff.int:
        requireRange(fieldEnd, fieldPos, 8, "ZIP64 compressed size")
        compressedSize = toIntChecked(read64(data, fieldPos), "compressed size")
        fieldPos += 8
      if localOffset == 0xffffffff.int:
        requireRange(fieldEnd, fieldPos, 8, "ZIP64 local header offset")
        localOffset = toIntChecked(read64(data, fieldPos), "local header offset")
        fieldPos += 8
      return
    pos += 4 + len

proc openZip*(path: string, limits = defaultZipLimits()): XlsxZipArchive =
  ## Open `path` and parse its central directory without loading entry data.
  result = XlsxZipArchive()
  result.memFile = memfiles.open(path)
  result.size = result.memFile.size.int
  result.data = cast[ptr UncheckedArray[byte]](result.memFile.mem)

  try:
    let eocd = findEndOfCentralDir(result.data, result.size)
    var
      numEntries: int
      centralSize: int
      centralOffset: int
      centralEnd = eocd

    if eocd >= 20 and read32(result.data, eocd - 20) == zip64LocatorSignature:
      requireRange(result.size, eocd - 20, 20, "ZIP64 locator")
      requireRange(result.size, eocd - 4, 4, "ZIP64 locator disk count")
      if read32(result.data, eocd - 16) != 0 or read32(result.data, eocd - 4) != 1:
        failFormat("multi-disk ZIP archives are not supported")
      let zip64Eocd = toIntChecked(read64(result.data, eocd - 12),
                                   "ZIP64 end of central directory offset")
      requireRange(result.size, zip64Eocd, 56, "ZIP64 end of central directory")
      if read32(result.data, zip64Eocd) != zip64EndOfCentralDirSignature:
        failFormat("invalid ZIP64 end of central directory signature")
      numEntries = toIntChecked(read64(result.data, zip64Eocd + 32), "entry count")
      centralSize = toIntChecked(read64(result.data, zip64Eocd + 40),
                                 "central directory size")
      centralOffset = toIntChecked(read64(result.data, zip64Eocd + 48),
                                   "central directory offset")
      centralEnd = zip64Eocd
    else:
      numEntries = int(read16(result.data, eocd + 10))
      centralSize = int(read32(result.data, eocd + 12))
      centralOffset = int(read32(result.data, eocd + 16))
      if numEntries == 0xffff or centralSize == 0xffffffff.int or
         centralOffset == 0xffffffff.int:
        failFormat("ZIP64 fields require a ZIP64 locator")

    if numEntries > limits.maxEntries:
      failLimit("ZIP archive contains too many entries")
    if centralSize > centralEnd:
      failFormat("invalid central directory size")
    let centralStart = centralEnd - centralSize
    let baseOffset = centralStart - centralOffset
    if baseOffset < 0:
      failFormat("invalid central directory offset")

    var pos = centralStart
    var totalUncompressed = 0'i64
    result.entries = newSeqOfCap[XlsxZipEntry](numEntries)
    for _ in 0 ..< numEntries:
      requireRange(centralEnd, pos, 46, "central directory header")
      if read32(result.data, pos) != centralHeaderSignature:
        failFormat("invalid central directory signature")
      let
        flags = read16(result.data, pos + 8)
        methodCode = read16(result.data, pos + 10)
        crc32 = read32(result.data, pos + 16)
        nameLen = int(read16(result.data, pos + 28))
        extraLen = int(read16(result.data, pos + 30))
        commentLen = int(read16(result.data, pos + 32))
        diskStart = int(read16(result.data, pos + 34))
      var
        compressedSize = int(read32(result.data, pos + 20))
        uncompressedSize = int(read32(result.data, pos + 24))
        localOffset = int(read32(result.data, pos + 42))

      if methodCode notin [0'u16, 8'u16]:
        failFormat("unsupported ZIP compression method: " & $methodCode)
      if diskStart != 0:
        failFormat("multi-disk ZIP archives are not supported")
      if nameLen > limits.maxNameLen:
        failLimit("ZIP entry name is longer than the configured limit")

      pos += 46
      requireRange(centralEnd, pos, nameLen + extraLen + commentLen,
                   "central directory record")
      var name = newString(nameLen)
      for i in 0 ..< nameLen:
        name[i] = char(result.data[pos + i])
      let extraStart = pos + nameLen
      parseExtra64(result.data, extraStart, extraStart + extraLen,
                   uncompressedSize, compressedSize, localOffset)
      pos += nameLen + extraLen + commentLen

      if uncompressedSize == 0xffffffff.int or compressedSize == 0xffffffff.int or
         localOffset == 0xffffffff.int:
        failFormat("missing ZIP64 extra field")
      if compressedSize > result.size - baseOffset:
        failFormat("compressed size is outside the archive")
      if uncompressedSize > limits.maxEntryUncompressed:
        failLimit("ZIP entry exceeds the uncompressed size limit")
      totalUncompressed += int64(uncompressedSize)
      if totalUncompressed > limits.maxTotalUncompressed:
        failLimit("ZIP archive exceeds the total uncompressed size limit")
      if compressedSize > 0 and
         uncompressedSize div compressedSize > limits.maxCompressionRatio:
        failLimit("ZIP entry exceeds the compression ratio limit")

      let normalized = normalizeName(name, flags, limits)
      if normalized in result.byName:
        failFormat("duplicate ZIP entry: " & normalized)
      let kind = if normalized.endsWith("/"): zkDirectory else: zkFile
      result.byName[normalized] = result.entries.len
      result.entries.add XlsxZipEntry(
        name: normalized,
        kind: kind,
        flags: flags,
        compression: (if methodCode == 0: zmStored else: zmDeflate),
        crc32: crc32,
        compressedSize: compressedSize,
        uncompressedSize: uncompressedSize,
        localHeaderOffset: baseOffset + localOffset
      )

    if pos != centralEnd:
      failFormat("central directory has trailing records")
  except CatchableError:
    result.memFile.close()
    raise

proc close*(archive: XlsxZipArchive) =
  ## Release the memory mapping. Calls after this one are undefined.
  archive.memFile.close()

proc count*(archive: XlsxZipArchive): int {.inline.} =
  ## Number of central-directory records, including directories.
  archive.entries.len

iterator entries*(archive: XlsxZipArchive): XlsxZipEntry =
  ## Iterate over all central-directory records, including directories.
  for entry in archive.entries:
    yield entry

proc hasEntry*(archive: XlsxZipArchive, name: string): bool {.inline.} =
  ## Whether `name` is present in the central directory.
  name in archive.byName

proc entry*(archive: XlsxZipArchive, name: string): XlsxZipEntry =
  ## Return metadata for `name` or raise `XlsxZipFormatError`.
  let index = archive.byName.getOrDefault(name, -1)
  if index < 0:
    failFormat("ZIP entry not found: " & name)
  archive.entries[index]

proc buildHuffman(lengths: openArray[byte]): Huffman =
  for length in lengths:
    if int(length) > 15:
      failFormat("invalid Huffman code length")
    if length > 0:
      inc result.counts[int(length)]
  var
    code: uint32
    index: uint16
  for bits in 1 .. 15:
    code = (code + uint32(result.counts[bits - 1])) shl 1
    if code + uint32(result.counts[bits]) > (1'u32 shl bits):
      failFormat("oversubscribed Huffman tree")
    result.firstCode[bits] = code
    result.firstIndex[bits] = index
    index += uint16(result.counts[bits])
  result.symbols = newSeqOfCap[uint16](index)
  for bits in 1 .. 15:
    for symbol, length in lengths:
      if int(length) == bits:
        result.symbols.add uint16(symbol)

proc getBits(reader: XlsxZipReader, count: int): uint32 =
  if count < 0 or count > 24:
    failFormat("invalid DEFLATE bit count")
  while reader.bitCount < count:
    if reader.dataPos >= reader.dataEnd:
      failFormat("unexpected end of DEFLATE stream")
    reader.bitBuf = reader.bitBuf or
      (uint64(reader.archive.data[reader.dataPos]) shl reader.bitCount)
    inc reader.dataPos
    reader.bitCount += 8
  result = uint32(reader.bitBuf and ((1'u64 shl count) - 1))
  reader.bitBuf = reader.bitBuf shr count
  reader.bitCount -= count

proc alignToByte(reader: XlsxZipReader) {.inline.} =
  let drop = reader.bitCount mod 8
  reader.bitBuf = reader.bitBuf shr drop
  reader.bitCount -= drop

proc reverseBits(value: uint32, bits: int): uint32 {.inline.} =
  for i in 0 ..< bits:
    result = (result shl 1) or ((value shr i) and 1'u32)

proc decodeSymbol(reader: XlsxZipReader, tree: Huffman): uint16 =
  # DEFLATE emits Huffman codes least-significant bit first. `code` therefore
  # holds the reversed canonical code and is reversed again for lookup.
  var code: uint32
  for bits in 1 .. 15:
    code = code or (reader.getBits(1) shl (bits - 1))
    let
      canonical = reverseBits(code, bits)
      count = int(tree.counts[bits])
    if count > 0 and canonical >= tree.firstCode[bits] and
       canonical < tree.firstCode[bits] + uint32(count):
      let index = int(tree.firstIndex[bits]) + int(canonical - tree.firstCode[bits])
      if index >= tree.symbols.len:
        failFormat("invalid Huffman symbol")
      return tree.symbols[index]
  failFormat("invalid Huffman code")

proc readDynamicTrees(reader: XlsxZipReader) =
  let
    literalCount = int(reader.getBits(5)) + 257
    distanceCount = int(reader.getBits(5)) + 1
    codeLengthCount = int(reader.getBits(4)) + 4
  if literalCount > 286 or distanceCount > 32:
    failFormat("invalid DEFLATE tree size")

  var codeLengths: array[19, byte]
  for i in 0 ..< codeLengthCount:
    codeLengths[codeLengthOrder[i]] = byte(reader.getBits(3))
  let codeTree = buildHuffman(codeLengths)

  var lengths: array[320, byte]
  var index = 0
  while index < literalCount + distanceCount:
    let symbol = reader.decodeSymbol(codeTree)
    case int(symbol)
    of 0 .. 15:
      lengths[index] = byte(symbol)
      inc index
    of 16:
      if index == 0:
        failFormat("invalid Huffman length repeat")
      let previous = lengths[index - 1]
      let repeat = int(reader.getBits(2)) + 3
      if index + repeat > lengths.len:
        failFormat("invalid Huffman length repeat")
      for _ in 0 ..< repeat:
        lengths[index] = previous
        inc index
    of 17:
      let repeat = int(reader.getBits(3)) + 3
      if index + repeat > lengths.len:
        failFormat("invalid Huffman zero repeat")
      inc index, repeat
    of 18:
      let repeat = int(reader.getBits(7)) + 11
      if index + repeat > lengths.len:
        failFormat("invalid Huffman zero repeat")
      inc index, repeat
    else:
      failFormat("invalid code-length symbol")

  reader.litTree = buildHuffman(lengths[0 ..< literalCount])
  reader.distTree = buildHuffman(lengths[literalCount ..< literalCount + distanceCount])

proc readFixedTrees(reader: XlsxZipReader) =
  var lengths: array[288, byte]
  for i in 0 ..< 144: lengths[i] = 8
  for i in 144 ..< 256: lengths[i] = 9
  for i in 256 ..< 280: lengths[i] = 7
  for i in 280 ..< 288: lengths[i] = 8
  reader.litTree = buildHuffman(lengths)
  var distLengths: array[32, byte]
  for i in 0 ..< 32: distLengths[i] = 5
  reader.distTree = buildHuffman(distLengths)

proc emitByte(reader: XlsxZipReader, output: var openArray[byte], written: var int,
              limit: int, b: byte) =
  reader.window[reader.outPos and (32 * 1024 - 1)] = b
  inc reader.outPos
  inc reader.produced
  if written < limit:
    output[written] = b
    inc written
  reader.crc.appendCrcByte(b)

proc finishEntry(reader: XlsxZipReader) {.gcsafe.}

proc startBlock(reader: XlsxZipReader) =
  if reader.produced > reader.entry.uncompressedSize:
    failFormat("DEFLATE stream produced too much data")
  while true:
    reader.finalBlock = reader.getBits(1) != 0
    case reader.getBits(2)
    of 0:
      reader.alignToByte()
      let len = int(reader.getBits(16))
      if int(reader.getBits(16)) != (len xor 0xffff):
        failFormat("invalid stored DEFLATE block length")
      reader.storedRemaining = len
      if len > 0:
        break
      if reader.finalBlock:
        reader.finishEntry()
        return
      # An empty non-final stored block is legal; consume the next header.
    of 1:
      reader.readFixedTrees()
      break
    of 2:
      reader.readDynamicTrees()
      break
    else:
      failFormat("reserved DEFLATE block type")
  reader.blockStarted = true

proc finishEntry(reader: XlsxZipReader) {.gcsafe.} =
  if reader.produced != reader.entry.uncompressedSize:
    failFormat("entry size does not match its central directory record")
  if reader.crc.finalCrc() != reader.entry.crc32:
    failFormat("CRC32 check failed for ZIP entry: " & reader.entry.name)
  reader.finished = true

proc entryDataStart(archive: XlsxZipArchive, e: XlsxZipEntry): int =
  ## Validate the local header and return the offset of the compressed bytes.
  if e.kind != zkFile:
    failFormat("ZIP entry is a directory: " & e.name)
  requireRange(archive.size, e.localHeaderOffset, 30, "local file header")
  if read32(archive.data, e.localHeaderOffset) != localHeaderSignature:
    failFormat("invalid local file header for: " & e.name)
  if read16(archive.data, e.localHeaderOffset + 8) !=
     (if e.compression == zmStored: 0'u16 else: 8'u16):
    failFormat("local and central compression methods differ")

  let
    nameLen = int(read16(archive.data, e.localHeaderOffset + 26))
    extraLen = int(read16(archive.data, e.localHeaderOffset + 28))
    nameStart = e.localHeaderOffset + 30
    dataStart = nameStart + nameLen + extraLen
  requireRange(archive.size, nameStart, nameLen + extraLen, "local file header")
  if nameLen > e.name.len:
    failFormat("local file name is longer than the central directory name")
  for i in 0 ..< nameLen:
    if char(archive.data[nameStart + i]) != e.name[i]:
      failFormat("local and central file names differ")
  requireRange(archive.size, dataStart, e.compressedSize, "entry data")
  result = dataStart

proc rawEntryData*(archive: XlsxZipArchive, name: string): XlsxZipRawData =
  ## Borrow the compressed bytes of `name` without inflating or copying them.
  ## This is what a lossless save uses to copy an unmodified part verbatim.
  let e = archive.entry(name)
  let dataStart = archive.entryDataStart(e)
  result = XlsxZipRawData(
    data: cast[ptr UncheckedArray[byte]](archive.data[dataStart].addr),
    len: e.compressedSize
  )

proc initXlCrc32*(): XlsxCrc32 =
  ## Start an incremental CRC32 calculation for a streamed ZIP entry.
  XlsxCrc32(state: initCrc())

proc update*(crc: var XlsxCrc32, data: string) =
  ## Feed `data` into the CRC32 calculation.
  if data.len > 0:
    crc.state.updateCrc(cast[ptr UncheckedArray[byte]](data[0].addr), data.len)

proc value*(crc: var XlsxCrc32): uint32 =
  ## Return the final CRC32. Call this only after all chunks were fed in.
  crc.state.finalCrc()

proc zipCrc32*(data: string): uint32 =
  ## CRC32 of a byte string, matching the value stored in ZIP entries.
  if data.len == 0: return 0
  var state = initCrc()
  state.updateCrc(cast[ptr UncheckedArray[byte]](data[0].addr), data.len)
  state.finalCrc()

proc zipCrc32Ptr*(source: pointer, length: int): uint32 =
  ## CRC32 of `length` bytes at `source`, matching the ZIP entry field.
  if length < 0:
    raise newException(XlsxZipFormatError, "negative CRC32 length")
  if length == 0: return 0
  var state = initCrc()
  state.updateCrc(cast[ptr UncheckedArray[byte]](source), length)
  state.finalCrc()

proc openEntry*(archive: XlsxZipArchive, name: string): XlsxZipReader =
  ## Prepare a streaming reader for `name`.
  let e = archive.entry(name)
  let dataStart = archive.entryDataStart(e)

  result = XlsxZipReader(
    archive: archive,
    entry: e,
    dataPos: dataStart,
    dataEnd: dataStart + e.compressedSize,
    crc: initCrc()
  )
  if e.compression == zmDeflate:
    result.startBlock()
  else:
    result.storedRemaining = e.uncompressedSize
    result.finalBlock = true
    result.blockStarted = true
    if e.uncompressedSize == 0:
      result.finishEntry()

proc read*(reader: XlsxZipReader, output: var openArray[byte], maxBytes = -1): int =
  ## Inflate up to `maxBytes` bytes (or the whole output buffer when negative).
  ## Returns 0 at end of entry. Repeated calls always return the same bytes
  ## from the entry in order.
  if reader.finished:
    return 0
  let limit = if maxBytes < 0: output.len else: min(maxBytes, output.len)
  if limit == 0:
    return 0
  var written = 0

  while written < limit and not reader.finished:
    if reader.storedRemaining > 0:
      let chunk = min(limit - written, reader.storedRemaining)
      for _ in 0 ..< chunk:
        reader.emitByte(output, written, limit, byte(reader.getBits(8)))
        dec reader.storedRemaining
      if reader.storedRemaining == 0:
        if reader.finalBlock:
          reader.finishEntry()
        else:
          reader.blockStarted = false
          reader.startBlock()
      continue

    if reader.copyRemaining > 0:
      let chunk = min(limit - written, reader.copyRemaining)
      for _ in 0 ..< chunk:
        let source = (reader.outPos - reader.copyDistance) and (32 * 1024 - 1)
        if reader.outPos < reader.copyDistance:
          failFormat("invalid DEFLATE back-reference")
        reader.emitByte(output, written, limit, reader.window[source])
        dec reader.copyRemaining
      continue

    let symbol = reader.decodeSymbol(reader.litTree)
    if int(symbol) < 256:
      reader.emitByte(output, written, limit, byte(symbol))
    elif symbol == 256:
      if reader.finalBlock:
        reader.finishEntry()
      else:
        reader.blockStarted = false
        reader.startBlock()
    elif int(symbol) <= 285:
      let
        index = int(symbol) - 257
        extra = reader.getBits(lengthExtra[index])
        length = lengthBase[index] + int(extra)
      let distSymbol = reader.decodeSymbol(reader.distTree)
      if int(distSymbol) >= distanceBase.len:
        failFormat("invalid DEFLATE distance symbol")
      let
        distIndex = int(distSymbol)
        distExtra = reader.getBits(distanceExtra[distIndex])
        distance = distanceBase[distIndex] + int(distExtra)
      if distance > reader.outPos or distance > 32 * 1024:
        failFormat("invalid DEFLATE distance")
      reader.copyRemaining = length
      reader.copyDistance = distance
    else:
      failFormat("invalid DEFLATE length symbol")

  if reader.finished and written == limit:
    # The CRC has already been verified by finishEntry.
    discard
  result = written

proc readEntry*(archive: XlsxZipArchive, name: string, chunkSize = 64 * 1024): string =
  ## Read a whole entry into a string. Prefer `openEntry` for large parts.
  if chunkSize <= 0:
    failFormat("invalid chunk size")
  let e = archive.entry(name)
  var reader = archive.openEntry(name)
  result = newString(e.uncompressedSize)
  var pos = 0
  var buffer = newSeq[byte](chunkSize)
  while true:
    let got = reader.read(buffer)
    if got == 0: break
    if pos + got > result.len:
      failFormat("entry produced more data than declared")
    copyMem(result[pos].addr, buffer[0].addr, got)
    inc pos, got
  result.setLen(pos)

proc validateDeflateStream*(data: ptr UncheckedArray[byte], compressedLen,
                            expectedLen: int, expectedCrc: uint32): bool =
  ## Inflate a standalone DEFLATE stream with a small output buffer and verify
  ## both its uncompressed length and CRC32. Used to choose a realignment
  ## marker when joining independently compressed blocks.
  if compressedLen <= 0 or expectedLen < 0:
    return false
  var archive = new(XlsxZipArchive)
  archive.data = data
  archive.size = compressedLen
  var reader = new(XlsxZipReader)
  reader.archive = archive
  reader.entry = XlsxZipEntry(
    name: "", kind: zkFile, flags: 0, compression: zmDeflate,
    crc32: expectedCrc, compressedSize: compressedLen,
    uncompressedSize: expectedLen, localHeaderOffset: 0)
  reader.dataEnd = compressedLen
  reader.crc = initCrc()
  try:
    reader.startBlock()
    var output: array[4096, byte]
    while not reader.finished:
      if reader.read(output, output.len) == 0:
        break
    result = reader.finished and reader.produced == expectedLen
  except CatchableError:
    result = false
