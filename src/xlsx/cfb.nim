#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Minimal OLE/CFB compound file reader.
##
## The encrypted OOXML format (MS-OFFCRYPTO) stores `EncryptionInfo` and
## `EncryptedPackage` as streams in a CFB container. This module implements
## only the subset needed to read those streams; it is not a general-purpose
## CFB writer or editor.

import std/[endians, memfiles, strutils, tables, unicode]

proc cfbLower(name: string): string =
  name.toLowerAscii()

type
  XlsxCfbError* = object of CatchableError
    ## Base error for malformed CFB input.

  XlsxCfbFormatError* = object of XlsxCfbError
    ## The CFB structure is malformed or unsupported.

  XlsxCfbLimitError* = object of XlsxCfbError
    ## A CFB safety limit was exceeded.

  CfbEntryKind = enum
    cfbEmpty = 0'u8
    cfbStorage = 1'u8
    cfbStream = 2'u8
    cfbRoot = 5'u8

  CfbEntry = object
    name: string
    kind: CfbEntryKind
    startSector: uint32
    streamSize: uint64

  XlsxCfb* = ref object
    ## Open CFB container.
    memFile: MemFile
    data: ptr UncheckedArray[byte]
    size: int
    sectorSize: int
    miniSectorSize: int
    miniStreamCutoff: uint32
    fat: seq[uint32]
    miniFat: seq[uint32]
    miniStream: seq[byte]
    entries: Table[string, CfbEntry]

const
  cfbSignature = [0xD0'u8, 0xCF'u8, 0x11'u8, 0xE0'u8, 0xA1'u8, 0xB1'u8,
                  0x1A'u8, 0xE1'u8]
  cfbMaxEntries = 4096
  cfbMaxStreamSize = 512 * 1024 * 1024'i64
  cfbMaxFatSectors = 1_000_000
  endOfChain = 0xFFFFFFFE'u32
  freeSect = 0xFFFFFFFF'u32

proc failCfb(msg: string) {.noreturn.} =
  raise newException(XlsxCfbFormatError, msg)

proc failCfbLimit(msg: string) {.noreturn.} =
  raise newException(XlsxCfbLimitError, msg)

proc u16le(p: ptr UncheckedArray[byte], off: int): uint16 {.inline.} =
  var v: uint16
  littleEndian16(addr v, unsafeAddr p[off])
  v

proc u32le(p: ptr UncheckedArray[byte], off: int): uint32 {.inline.} =
  var v: uint32
  littleEndian32(addr v, unsafeAddr p[off])
  v

proc u64le(p: ptr UncheckedArray[byte], off: int): uint64 {.inline.} =
  var v: uint64
  littleEndian64(addr v, unsafeAddr p[off])
  v

proc isCfbFile*(path: string): bool =
  ## Return true when `path` starts with the CFB/OLE signature.
  var f: MemFile
  try:
    f = memfiles.open(path, mode = fmRead)
  except CatchableError:
    return false
  try:
    if f.size < 8:
      return false
    let data = cast[ptr UncheckedArray[byte]](f.mem)
    for i in 0 ..< 8:
      if data[i] != cfbSignature[i]:
        return false
    return true
  finally:
    close(f)

proc sectorOffset(cfb: XlsxCfb, sector: uint32): int {.inline.} =
  # Sector 0 is immediately after the 512-byte header.
  512 + sector.int * cfb.sectorSize

proc readFat(cfb: XlsxCfb, header: ptr UncheckedArray[byte]) =
  let fatSectorCount = u32le(header, 44).int
  if fatSectorCount < 0 or fatSectorCount > cfbMaxFatSectors:
    failCfbLimit("CFB FAT sector count exceeds limit")
  var difatSectors = newSeq[uint32](fatSectorCount)
  # First 109 DIFAT entries are in the header.
  var n = 0
  for i in 0 ..< 109:
    if n >= fatSectorCount: break
    let s = u32le(header, 76 + i * 4)
    if s == freeSect: break
    difatSectors[n] = s
    inc n
  # Additional DIFAT sectors if needed.
  var difatSector = u32le(header, 68)
  var difatGuard = 0
  while n < fatSectorCount and difatSector != endOfChain and difatSector != freeSect:
    inc difatGuard
    if difatGuard > cfbMaxFatSectors:
      failCfb("CFB DIFAT chain too long")
    let off = cfb.sectorOffset(difatSector)
    if off < 0 or off + cfb.sectorSize > cfb.size:
      failCfb("CFB DIFAT sector out of bounds")
    let entriesPerDifat = cfb.sectorSize div 4 - 1
    for i in 0 ..< entriesPerDifat:
      if n >= fatSectorCount: break
      let s = u32le(cfb.data, off + i * 4)
      if s == freeSect: break
      difatSectors[n] = s
      inc n
    difatSector = u32le(cfb.data, off + cfb.sectorSize - 4)
  if n != fatSectorCount:
    failCfb("CFB DIFAT entries do not match FAT sector count")

  let fatEntriesPerSector = cfb.sectorSize div 4
  cfb.fat.setLen(fatSectorCount * fatEntriesPerSector)
  for i in 0 ..< fatSectorCount:
    let off = cfb.sectorOffset(difatSectors[i])
    if off < 0 or off + cfb.sectorSize > cfb.size:
      failCfb("CFB FAT sector out of bounds")
    for j in 0 ..< fatEntriesPerSector:
      cfb.fat[i * fatEntriesPerSector + j] = u32le(cfb.data, off + j * 4)

proc readRegularChain(cfb: XlsxCfb, startSector: uint32, maxBytes: int64): seq[byte] =
  if startSector == endOfChain or startSector == freeSect:
    return @[]
  var sector = startSector
  var guard = 0
  result = @[]
  while sector != endOfChain and sector != freeSect:
    inc guard
    if guard > cfb.fat.len + 1:
      failCfb("CFB chain loop detected")
    let idx = sector.int
    if idx < 0 or idx >= cfb.fat.len:
      failCfb("CFB FAT sector index out of bounds")
    if result.len.int64 >= maxBytes:
      break
    let oldLen = result.len
    result.setLen(oldLen + cfb.sectorSize)
    let off = cfb.sectorOffset(sector)
    if off < 0 or off + cfb.sectorSize > cfb.size:
      failCfb("CFB sector out of bounds")
    copyMem(addr result[oldLen], addr cfb.data[off], cfb.sectorSize)
    sector = cfb.fat[idx]

proc readMiniChain(cfb: XlsxCfb, startSector: uint32, maxBytes: int64): seq[byte] =
  if startSector == endOfChain or startSector == freeSect:
    return @[]
  var sector = startSector
  var guard = 0
  result = @[]
  while sector != endOfChain and sector != freeSect:
    inc guard
    if guard > cfb.miniFat.len + 1:
      failCfb("CFB mini chain loop detected")
    let idx = sector.int
    if idx < 0 or idx >= cfb.miniFat.len:
      failCfb("CFB mini FAT sector index out of bounds")
    if result.len.int64 >= maxBytes:
      break
    let oldLen = result.len
    result.setLen(oldLen + cfb.miniSectorSize)
    let off = sector.int * cfb.miniSectorSize
    if off < 0 or off + cfb.miniSectorSize > cfb.miniStream.len:
      failCfb("CFB mini stream sector out of bounds")
    copyMem(addr result[oldLen], addr cfb.miniStream[off], cfb.miniSectorSize)
    sector = cfb.miniFat[idx]

proc readMiniFat(cfb: XlsxCfb, header: ptr UncheckedArray[byte]) =
  let miniFatStart = u32le(header, 60)
  let miniFatSectorCount = u32le(header, 64).int
  if miniFatSectorCount < 0 or miniFatSectorCount > cfbMaxFatSectors:
    failCfbLimit("CFB mini FAT sector count exceeds limit")
  if miniFatSectorCount == 0:
    cfb.miniFat = @[]
    return
  let entriesPerSector = cfb.sectorSize div 4
  cfb.miniFat.setLen(miniFatSectorCount * entriesPerSector)
  var sector = miniFatStart
  var i = 0
  var guard = 0
  while sector != endOfChain and sector != freeSect and i < miniFatSectorCount:
    inc guard
    if guard > cfb.fat.len + 1:
      failCfb("CFB mini FAT chain loop detected")
    let idx = sector.int
    if idx < 0 or idx >= cfb.fat.len:
      failCfb("CFB mini FAT sector index out of bounds")
    let off = cfb.sectorOffset(sector)
    if off < 0 or off + cfb.sectorSize > cfb.size:
      failCfb("CFB mini FAT sector out of bounds")
    for j in 0 ..< entriesPerSector:
      cfb.miniFat[i * entriesPerSector + j] = u32le(cfb.data, off + j * 4)
    sector = cfb.fat[idx]
    inc i
  if i != miniFatSectorCount:
    failCfb("CFB mini FAT chain shorter than expected")

proc parseEntryName(data: ptr UncheckedArray[byte], off: int): string =
  let nameLen = u16le(data, off + 64).int
  if nameLen < 0 or nameLen > 64:
    failCfb("CFB directory entry name length invalid")
  # nameLen includes terminating UTF-16LE null
  let charCount = if nameLen >= 2: nameLen div 2 - 1 else: 0
  if charCount < 0: return ""
  var runes = newSeq[Rune](charCount)
  for i in 0 ..< charCount:
    let code = u16le(data, off + i * 2).int
    runes[i] = Rune(code)
  $runes

proc readDirectory(cfb: XlsxCfb, header: ptr UncheckedArray[byte]) =
  let dirStart = u32le(header, 48)
  let raw = cfb.readRegularChain(dirStart, cfbMaxEntries.int64 * 128)
  if raw.len mod 128 != 0:
    failCfb("CFB directory size is not a multiple of 128")
  let entryCount = raw.len div 128
  if entryCount > cfbMaxEntries:
    failCfbLimit("CFB directory entry count exceeds limit")
  let data = cast[ptr UncheckedArray[byte]](unsafeAddr raw[0])
  var rootStart: uint32 = endOfChain
  var rootSize: uint64 = 0
  # First pass: find root entry for mini stream.
  if entryCount > 0:
    if data[66] == ord(cfbRoot).byte:
      rootStart = u32le(data, 116)
      rootSize = u64le(data, 120)
  if rootStart != endOfChain and rootStart != freeSect and rootSize > 0:
    if rootSize > cfbMaxStreamSize.uint64:
      failCfbLimit("CFB mini stream exceeds size limit")
    cfb.miniStream = cfb.readRegularChain(rootStart, rootSize.int64)
    if cfb.miniStream.len.int64 > rootSize.int64:
      cfb.miniStream.setLen(rootSize.int)

  for i in 0 ..< entryCount:
    let off = i * 128
    let kindByte = data[off + 66]
    let kind = case kindByte
      of 0'u8: cfbEmpty
      of 1'u8: cfbStorage
      of 2'u8: cfbStream
      of 5'u8: cfbRoot
      else: cfbEmpty
    if kind == cfbEmpty or kind == cfbStorage or kind == cfbRoot:
      continue
    let name = parseEntryName(data, off)
    if name.len == 0:
      continue
    let startSector = u32le(data, off + 116)
    let streamSize = u64le(data, off + 120)
    if streamSize.int64 > cfbMaxStreamSize:
      failCfbLimit("CFB stream exceeds size limit: " & name)
    cfb.entries[cfbLower(name)] = CfbEntry(
      name: name, kind: kind, startSector: startSector, streamSize: streamSize
    )

proc openCfb*(path: string): XlsxCfb =
  ## Open a CFB/OLE container for stream reads.
  result = XlsxCfb()
  result.memFile = memfiles.open(path, mode = fmRead)
  try:
    result.size = result.memFile.size
    if result.size < 512:
      failCfb("CFB file too small")
    result.data = cast[ptr UncheckedArray[byte]](result.memFile.mem)
    let header = result.data
    for i in 0 ..< 8:
      if header[i] != cfbSignature[i]:
        failCfb("not a CFB/OLE file")
    let minorVersion = u16le(header, 24)
    let majorVersion = u16le(header, 26)
    let byteOrder = u16le(header, 28)
    if byteOrder != 0xFFFE'u16:
      failCfb("CFB byte order not supported")
    let sectorShift = u16le(header, 30).int
    let miniSectorShift = u16le(header, 32).int
    if sectorShift < 7 or sectorShift > 31 or miniSectorShift < 1 or miniSectorShift > 31:
      failCfb("CFB sector shift invalid")
    result.sectorSize = 1 shl sectorShift
    result.miniSectorSize = 1 shl miniSectorShift
    result.miniStreamCutoff = u32le(header, 56)
    discard minorVersion
    discard majorVersion
    result.entries = initTable[string, CfbEntry]()
    result.readFat(header)
    result.readMiniFat(header)
    result.readDirectory(header)
  except CatchableError:
    close(result.memFile)
    raise

proc close*(cfb: XlsxCfb) =
  ## Release the underlying memory mapping.
  if cfb.memFile.mem != nil:
    close(cfb.memFile)

proc hasStream*(cfb: XlsxCfb, name: string): bool =
  ## Whether a stream named `name` exists (case-insensitive).
  cfbLower(name) in cfb.entries

proc readStream*(cfb: XlsxCfb, name: string): seq[byte] =
  ## Read the full content of stream `name`.
  let key = cfbLower(name)
  if key notin cfb.entries:
    failCfb("CFB stream not found: " & name)
  let entry = cfb.entries[key]
  if entry.streamSize == 0:
    return @[]
  var raw: seq[byte]
  if entry.streamSize < cfb.miniStreamCutoff.uint64:
    raw = cfb.readMiniChain(entry.startSector, entry.streamSize.int64)
  else:
    raw = cfb.readRegularChain(entry.startSector, entry.streamSize.int64)
  let want = entry.streamSize.int
  if raw.len < want:
    failCfb("CFB stream truncated: " & name)
  if raw.len > want:
    raw.setLen(want)
  raw
