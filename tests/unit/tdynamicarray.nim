## Unit tests for Phase 7.3b: dynamic-array formula writing.
##
## The expected XML is derived from real files produced by jmcnamara/XlsxWriter
## (`write_dynamic_array_formula`). Only the XML declaration differs (the writer
## omits `standalone="yes"`), so it is normalised before comparing a part.

import std/[os, strutils, options]
import ../../src/xlsx
import ../../src/xlsx/zipio

proc readPart(path, part: string): string =
  let archive = openZip(path)
  try:
    result = archive.readEntry(part)
  finally:
    archive.close()

proc stripDeclaration(xml: string): string =
  let close = xml.find("?>")
  if xml.startsWith("<?xml") and close >= 0:
    result = xml[close + 2 .. ^1]
    while result.len > 0 and result[0] in {'\n', '\r', ' '}:
      result = result[1 .. ^1]
  else:
    result = xml

block: # cell carries cm="1" plus t="array"/ref, and metadata part is emitted
  let path = getTempDir() / "xl-dynamic-array.xlsx"
  var writer = openStreamingWriter(path)
  writer.writeRow(1, @[dynamicArrayCell(0, "AVERAGE(TIMEVALUE(B1:B2))", "A1")])
  writer.close()

  let sheet = readPart(path, "xl/worksheets/sheet1.xml")
  doAssert "<c r=\"A1\" cm=\"1\"><f t=\"array\" ref=\"A1\">" in sheet
  doAssert "AVERAGE(TIMEVALUE(B1:B2))</f>" in sheet

  let metadata = readPart(path, "xl/metadata.xml")
  doAssert "<metadataType name=\"XLDAPR\" minSupportedVersion=\"120000\"" in metadata
  doAssert "<xda:dynamicArrayProperties fDynamic=\"1\" fCollapsed=\"0\"/>" in metadata
  doAssert "<cellMetadata count=\"1\"><bk><rc t=\"1\" v=\"0\"/></bk></cellMetadata>" in metadata

  let rels = readPart(path, "xl/_rels/workbook.xml.rels")
  doAssert "/relationships/sheetMetadata\" Target=\"metadata.xml\"" in rels

  let types = readPart(path, "[Content_Types].xml")
  doAssert "PartName=\"/xl/metadata.xml\"" in types
  doAssert "spreadsheetml.sheetMetadata+xml" in types
  removeFile(path)

const XlsxWriterMetadata =
  "<metadata xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" " &
  "xmlns:xda=\"http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray\">" &
  "<metadataTypes count=\"1\">" &
  "<metadataType name=\"XLDAPR\" minSupportedVersion=\"120000\" copy=\"1\" " &
  "pasteAll=\"1\" pasteValues=\"1\" merge=\"1\" splitFirst=\"1\" rowColShift=\"1\" " &
  "clearFormats=\"1\" clearComments=\"1\" assign=\"1\" coerce=\"1\" cellMeta=\"1\"/>" &
  "</metadataTypes>" &
  "<futureMetadata name=\"XLDAPR\" count=\"1\"><bk><extLst>" &
  "<ext uri=\"{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}\">" &
  "<xda:dynamicArrayProperties fDynamic=\"1\" fCollapsed=\"0\"/>" &
  "</ext></extLst></bk></futureMetadata>" &
  "<cellMetadata count=\"1\"><bk><rc t=\"1\" v=\"0\"/></bk></cellMetadata>" &
  "</metadata>"

block: # byte parity with XlsxWriter's xl/metadata.xml body
  let path = getTempDir() / "xl-dynamic-array-parity.xlsx"
  var writer = openStreamingWriter(path)
  writer.writeRow(1, @[dynamicArrayCell(0, "AVERAGE(TIMEVALUE(B1:B2))", "A1")])
  writer.close()
  doAssert stripDeclaration(readPart(path, "xl/metadata.xml")) ==
    XlsxWriterMetadata
  removeFile(path)

block: # dynamic array round-trips through the reader as an array formula
  let path = getTempDir() / "xl-dynamic-array2.xlsx"
  var writer = openStreamingWriter(path)
  writer.writeRow(1, @[dynamicArrayCell(0, "UNIQUE(A1:A3)", "B1")])
  writer.close()

  var reader = openReader(path)
  try:
    var rows: seq[XlsxStreamRow] = @[]
    for row in reader.sheet(0).rows:
      rows.add row
    let cell = rows[0].cells[0]
    doAssert cell.formulaType == sftArray
    doAssert cell.formulaRef == "B1"
  finally:
    reader.close()
  removeFile(path)

block: # no dynamic array -> no metadata part
  let path = getTempDir() / "xl-dynamic-array3.xlsx"
  var writer = openStreamingWriter(path)
  writer.writeRow(1, @[arrayFormulaCell(0, "SUM(A2:A3)", "A1:A3")])
  writer.close()
  let archive = openZip(path)
  doAssert not archive.hasEntry("xl/metadata.xml")
  archive.close()
  removeFile(path)

block: # style id is emitted before cm, like Excel/XlsxWriter
  let path = getTempDir() / "xl-dynamic-array-style.xlsx"
  var writer = openStreamingWriter(path)
  let style = writer.registry.registerFormat(
    fontStyle(boldFont()))
  writer.writeRow(1, @[
    dynamicArrayCell(0, "AVERAGE(TIMEVALUE(B1:B2))", "A1", style = style)])
  writer.close()
  let sheet = readPart(path, "xl/worksheets/sheet1.xml")
  doAssert ("s=\"" & $style & "\" cm=\"1\"") in sheet
  removeFile(path)

block: # dynamic array of a future function gets the _xlfn prefix
  let path = getTempDir() / "xl-dynamic-array-unique.xlsx"
  var writer = openStreamingWriter(path)
  writer.writeRow(1, @[numberCell(0), dynamicArrayCell(0, "UNIQUE(A1)", "B1")])
  writer.close()
  let sheet = readPart(path, "xl/worksheets/sheet1.xml")
  doAssert "<c r=\"B1\" cm=\"1\"><f t=\"array\" ref=\"B1\">_xlfn.UNIQUE(A1)</f>" in
    sheet
  removeFile(path)

echo "tdynamicarray: ok"
