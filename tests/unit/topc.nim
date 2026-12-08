## Unit tests for the OPC layer.

import std/[os, strutils]
import ../../src/xlsx/opc
import zippy/crc
import zippy/ziparchives

proc put16(data: var string, value: uint16) =
  data.add char(value and 0xff'u16)
  data.add char((value shr 8) and 0xff'u16)

proc put32(data: var string, value: uint32) =
  for shift in [0, 8, 16, 24]:
    data.add char((value shr shift) and 0xff'u32)

proc storedZip(entries: openArray[tuple[name, content: string]]): string =
  var
    offsets: seq[int]
    crcs: seq[uint32]
  for entry in entries:
    offsets.add result.len
    crcs.add crc32(entry.content)
    result.put32(0x04034b50'u32)
    result.put16(20)
    result.put16(0)
    result.put16(0)
    result.put16(0)
    result.put16(0)
    result.put32(crcs[offsets.high])
    result.put32(uint32(entry.content.len))
    result.put32(uint32(entry.content.len))
    result.put16(uint16(entry.name.len))
    result.put16(0)
    result.add entry.name
    result.add entry.content
  let centralStart = result.len
  for i, entry in entries:
    result.put32(0x02014b50'u32)
    result.put16(20)
    result.put16(20)
    result.put16(0)
    result.put16(0)
    result.put16(0)
    result.put16(0)
    result.put32(crcs[i])
    result.put32(uint32(entry.content.len))
    result.put32(uint32(entry.content.len))
    result.put16(uint16(entry.name.len))
    result.put16(0)
    result.put16(0)
    result.put16(0)
    result.put16(0)
    result.put32(0)
    result.put32(uint32(offsets[i]))
    result.add entry.name
  let centralSize = result.len - centralStart
  result.put32(0x06054b50'u32)
  result.put16(0)
  result.put16(0)
  result.put16(uint16(entries.len))
  result.put16(uint16(entries.len))
  result.put32(uint32(centralSize))
  result.put32(uint32(centralStart))
  result.put16(0)

proc writeTemp(name, data: string): string =
  result = getTempDir() / name
  writeFile(result, data)

proc testResolveTarget() =
  doAssert resolveTarget("xl/workbook.xml", "worksheets/sheet1.xml") ==
    "xl/worksheets/sheet1.xml"
  doAssert resolveTarget("xl/workbook.xml", "../docProps/core.xml") ==
    "docProps/core.xml"
  doAssert resolveTarget("xl/worksheets/sheet1.xml",
                         "../worksheets/sheet2.xml") ==
    "xl/worksheets/sheet2.xml"
  doAssert resolveTarget("xl/workbook.xml", "/xl/styles.xml") == "xl/styles.xml"
  doAssert resolveTarget("", "docProps/app.xml") == "docProps/app.xml"
  doAssertRaises(XlsxOpcFormatError):
    discard resolveTarget("xl/workbook.xml", "../../outside.xml")

proc testKnownPackage() =
  let pkg = openPackage("examples/files/data.xlsx")
  doAssert pkg.count == 8
  doAssert pkg.hasPart("xl/workbook.xml")
  doAssert pkg.hasPart("XL/WORKBOOK.XML")
  doAssert not pkg.hasPart("xl/missing.xml")
  doAssert pkg.part("xl/workbook.xml").contentType ==
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
  doAssert pkg.part("xl/printerSettings/printerSettings1.bin").size == 5420
  doAssert pkg.readPart("xl/workbook.xml") ==
    pkg.readPart(pkg.part("xl/workbook.xml"))

  let rootRels = pkg.relationships()
  doAssert rootRels.len == 3
  var workbookTarget = ""
  for rel in rootRels:
    if rel.kind.endsWith("/officeDocument"):
      workbookTarget = rel.target
      doAssert rel.id == "rId1"
      doAssert rel.mode == tmInternal
  doAssert workbookTarget == "xl/workbook.xml"
  doAssert pkg.relationships("xl/workbook.xml").len == 4
  pkg.close()

proc testUnknownPartPreserved() =
  let binary = @[0'u8, 1, 2, 255, 254, 128, 0, 65]
  var raw = newString(binary.len)
  for i, b in binary:
    raw[i] = char(b)
  let contentTypes = """<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>"""
  let rels = """<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"""
  let data = storedZip([
    ("[Content_Types].xml", contentTypes),
    ("_rels/.rels", rels),
    ("xl/custom.bin", raw)
  ])
  let path = writeTemp("xl-opc-unknown.zip", data)
  let pkg = openPackage(path)
  doAssert pkg.count == 1
  doAssert pkg.part("xl/custom.bin").contentType == "application/octet-stream"
  doAssert pkg.readPart("xl/custom.bin") == raw
  pkg.close()
  removeFile(path)

proc testStrictNamespaces() =
  # Relationship elements are matched by local name, so Strict OOXML packages
  # work even though their namespace URIs differ from Transitional OOXML.
  let contentTypes = """<?xml version="1.0"?><ct:Types xmlns:ct="http://purl.oclc.org/ooxml/package/content-types"><ct:Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></ct:Types>"""
  let rels = """<?xml version="1.0"?><r:Relationships xmlns:r="http://purl.oclc.org/ooxml/package/relationships"><r:Relationship Id="rId9" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument" Target="xl/workbook.xml"/></r:Relationships>"""
  let data = storedZip([
    ("[Content_Types].xml", contentTypes),
    ("_rels/.rels", rels),
    ("xl/workbook.xml", "<workbook/>")
  ])
  let path = writeTemp("xl-opc-strict.zip", data)
  let pkg = openPackage(path)
  doAssert pkg.relationships().len == 1
  doAssert pkg.relationships()[0].id == "rId9"
  doAssert pkg.relationships()[0].target == "xl/workbook.xml"
  pkg.close()
  removeFile(path)

proc testCorpus() =
  var files = 0
  for path in walkDirRec("tests/fixtures", yieldFilter = {pcFile}):
    if path.endsWith(".xlsx") or path.endsWith(".xltx"):
      inc files
      let reference = openZipArchive(path)
      let pkg = openPackage(path)
      for part in pkg.parts:
        doAssert pkg.readPart(part) == reference.extractFile(part.name),
          path & ": raw bytes differ for " & part.name
      for rel in pkg.relationships():
        if rel.mode == tmInternal:
          doAssert not rel.target.startsWith("/"), path
          doAssert not rel.target.contains(".."), path
      pkg.close()
      reference.close()
  doAssert files > 10

testResolveTarget()
testKnownPackage()
testUnknownPartPreserved()
testStrictNamespaces()
testCorpus()
echo "topc: all OPC layer tests passed"
