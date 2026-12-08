## Unit tests for the streaming ZIP layer.

import std/[os, strutils]
import ../../src/xlsx/zipio
import zippy
import zippy/crc
import zippy/ziparchives

type
  TestEntry = object
    name: string
    content: string
    compression: uint16
    descriptor: bool
    utf8: bool

proc put16(data: var string, value: uint16) =
  data.add char(value and 0xff'u16)
  data.add char((value shr 8) and 0xff'u16)

proc put32(data: var string, value: uint32) =
  for shift in [0, 8, 16, 24]:
    data.add char((value shr shift) and 0xff'u32)

proc put64(data: var string, value: uint64) =
  for shift in [0, 8, 16, 24, 32, 40, 48, 56]:
    data.add char((value shr shift) and 0xff'u64)

proc entryFlags(entry: TestEntry): uint16 =
  result = if entry.descriptor: 0x0008'u16 else: 0'u16
  if entry.utf8:
    result = result or 0x0800'u16

proc writeZip(entries: openArray[TestEntry], zip64 = false,
              corruptCrc = false): string =
  var
    localOffsets: seq[int]
    crcs: seq[uint32]
    compressed: seq[string]

  for entry in entries:
    localOffsets.add result.len
    let payload =
      if entry.compression == 0:
        entry.content
      else:
        compress(entry.content, DefaultCompression, dfDeflate)
    let crc = crc32(entry.content)
    crcs.add crc
    compressed.add payload
    let flags = entry.entryFlags
    let declaredCrc = if corruptCrc: crc xor 1 else: crc

    result.put32(0x04034b50'u32)
    result.put16(20)
    result.put16(flags)
    result.put16(entry.compression)
    result.put16(0) # time
    result.put16(0) # date
    result.put32(if entry.descriptor: 0'u32 else: declaredCrc)
    result.put32(if entry.descriptor: 0'u32 else: uint32(payload.len))
    result.put32(if entry.descriptor: 0'u32 else: uint32(entry.content.len))
    result.put16(uint16(entry.name.len))
    result.put16(0) # local extra length
    result.add entry.name
    result.add payload
    if entry.descriptor:
      result.put32(0x08074b50'u32)
      result.put32(declaredCrc)
      result.put32(uint32(payload.len))
      result.put32(uint32(entry.content.len))

  let centralStart = result.len
  for i, entry in entries:
    let offset =
      if zip64: 0xffffffff'u32 else: uint32(localOffsets[i])
    let compSize =
      if zip64: 0xffffffff'u32 else: uint32(compressed[i].len)
    let uncompSize =
      if zip64: 0xffffffff'u32 else: uint32(entry.content.len)
    let flags = entry.entryFlags

    result.put32(0x02014b50'u32)
    result.put16(20) # version made by
    result.put16(20) # version needed
    result.put16(flags)
    result.put16(entry.compression)
    result.put16(0)
    result.put16(0)
    result.put32(if corruptCrc: crcs[i] xor 1 else: crcs[i])
    result.put32(compSize)
    result.put32(uncompSize)
    result.put16(uint16(entry.name.len))
    result.put16(if zip64: 28'u16 else: 0'u16) # extra length
    result.put16(0) # comment length
    result.put16(0) # disk number
    result.put16(0) # internal attributes
    result.put32(0) # external attributes
    result.put32(offset)
    result.add entry.name
    if zip64:
      result.put16(0x0001'u16)
      result.put16(24'u16)
      result.put64(uint64(entry.content.len))
      result.put64(uint64(compressed[i].len))
      result.put64(uint64(localOffsets[i]))

  let centralSize = result.len - centralStart
  if zip64:
    let zip64Eocd = result.len
    result.put32(0x06064b50'u32)
    result.put64(44'u64) # size of this record after this field
    result.put16(45'u16) # version made by
    result.put16(45'u16) # version needed
    result.put32(0)
    result.put32(0)
    result.put64(uint64(entries.len))
    result.put64(uint64(entries.len))
    result.put64(uint64(centralSize))
    result.put64(uint64(centralStart))
    result.put32(0x07064b50'u32)
    result.put32(0)
    result.put64(uint64(zip64Eocd))
    result.put32(1)

  result.put32(0x06054b50'u32)
  result.put16(0)
  result.put16(0)
  result.put16(if zip64: 0xffff'u16 else: uint16(entries.len))
  result.put16(if zip64: 0xffff'u16 else: uint16(entries.len))
  result.put32(if zip64: 0xffffffff'u32 else: uint32(centralSize))
  result.put32(if zip64: 0xffffffff'u32 else: uint32(centralStart))
  result.put16(0)

proc writeTemp(name, data: string): string =
  result = getTempDir() / name
  writeFile(result, data)

proc assertReadsAs(archive: XlsxZipArchive, name, expected: string) =
  doAssert archive.readEntry(name) == expected
  for chunkSize in [1, 7, 4096]:
    let reader = archive.openEntry(name)
    var buffer = newSeq[byte](chunkSize)
    var actual: string
    while true:
      let got = reader.read(buffer)
      if got == 0: break
      actual.add cast[string](buffer[0 ..< got])
    doAssert actual == expected

proc testStoredAndDeflate() =
  let stored = "stored contents, not compressed\n" & repeat("abc", 100)
  let deflated = repeat("the quick brown fox jumps over the lazy dog\n", 2000)
  let data = writeZip([
    TestEntry(name: "stored.txt", content: stored, compression: 0, descriptor: false),
    TestEntry(name: "deflate.txt", content: deflated, compression: 8, descriptor: false),
    TestEntry(name: "empty.txt", content: "", compression: 0, descriptor: false)
  ])
  let path = writeTemp("xl-zipio-basic.zip", data)
  let archive = openZip(path)
  doAssert archive.count == 3
  doAssert archive.hasEntry("stored.txt")
  doAssert not archive.hasEntry("missing.txt")
  doAssert archive.entry("stored.txt").compression == zmStored
  doAssert archive.entry("deflate.txt").compression == zmDeflate
  assertReadsAs(archive, "stored.txt", stored)
  assertReadsAs(archive, "deflate.txt", deflated)
  assertReadsAs(archive, "empty.txt", "")
  archive.close()
  removeFile(path)

proc testDataDescriptor() =
  let content = repeat("descriptor payload\n", 500)
  let data = writeZip([
    TestEntry(name: "descriptor.txt", content: content, compression: 8, descriptor: true)
  ])
  let path = writeTemp("xl-zipio-descriptor.zip", data)
  let archive = openZip(path)
  doAssert (archive.entry("descriptor.txt").flags and 0x0008'u16) != 0
  assertReadsAs(archive, "descriptor.txt", content)
  archive.close()
  removeFile(path)

proc testZip64() =
  let content = repeat("zip64 payload\n", 300)
  let data = writeZip([
    TestEntry(name: "zip64.txt", content: content, compression: 8, descriptor: false),
    TestEntry(name: "zip64-directory/", content: "", compression: 0, descriptor: false)
  ], zip64 = true)
  let path = writeTemp("xl-zipio-zip64.zip", data)
  let archive = openZip(path)
  doAssert archive.count == 2
  doAssert archive.entry("zip64-directory/").kind == zkDirectory
  assertReadsAs(archive, "zip64.txt", content)
  archive.close()
  removeFile(path)

proc testUtf8Names() =
  let name = "café.txt"
  let content = repeat("UTF-8 entry name\n", 20)
  let data = writeZip([
    TestEntry(name: name, content: content, compression: 0,
              descriptor: false, utf8: true)
  ])
  let path = writeTemp("xl-zipio-utf8.zip", data)
  let archive = openZip(path)
  doAssert (archive.entry(name).flags and 0x0800'u16) != 0
  assertReadsAs(archive, name, content)
  archive.close()
  removeFile(path)

  let invalid = writeZip([
    TestEntry(name: "bad\xff.txt", content: "payload", compression: 0,
              descriptor: false, utf8: true)
  ])
  let invalidPath = writeTemp("xl-zipio-invalid-utf8.zip", invalid)
  doAssertRaises(XlsxZipFormatError):
    discard openZip(invalidPath)
  removeFile(invalidPath)

proc testBadEntries() =
  let good = "payload"
  let badCrc = writeZip([
    TestEntry(name: "bad.txt", content: good, compression: 0, descriptor: false)
  ], corruptCrc = true)
  let crcPath = writeTemp("xl-zipio-bad-crc.zip", badCrc)
  let crcArchive = openZip(crcPath)
  doAssertRaises(XlsxZipFormatError):
    discard crcArchive.readEntry("bad.txt")
  crcArchive.close()
  removeFile(crcPath)

  let traversal = writeZip([
    TestEntry(name: "../escape.txt", content: good, compression: 0, descriptor: false)
  ])
  let traversalPath = writeTemp("xl-zipio-traversal.zip", traversal)
  doAssertRaises(XlsxZipFormatError):
    discard openZip(traversalPath)
  removeFile(traversalPath)

  let basic = writeZip([
    TestEntry(name: "one.txt", content: good, compression: 0, descriptor: false)
  ])
  let limitPath = writeTemp("xl-zipio-limit.zip", basic)
  doAssertRaises(XlsxZipLimitError):
    discard openZip(limitPath, XlsxZipLimits(maxEntries: 0))
  doAssertRaises(XlsxZipLimitError):
    discard openZip(limitPath, XlsxZipLimits(maxEntryUncompressed: 1))
  removeFile(limitPath)

proc testCorpus() =
  var files = 0
  for path in walkDirRec("tests/fixtures", yieldFilter = {pcFile}):
    if path.endsWith(".xlsx") or path.endsWith(".xltx"):
      inc files
      let reference = openZipArchive(path)
      let archive = openZip(path)
      for name in reference.walkFiles:
        doAssert archive.hasEntry(name), path & ": missing " & name
        doAssert archive.readEntry(name) == reference.extractFile(name),
          path & ": content differs for " & name
      archive.close()
      reference.close()
  doAssert files > 10

testStoredAndDeflate()
testDataDescriptor()
testUtf8Names()
testZip64()
testBadEntries()
testCorpus()
echo "tzipio: all ZIP layer tests passed"
