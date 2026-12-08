## Unit tests for ECMA-376 worksheet element ordering.

import std/[os, strutils, xmltree]
import ../../src/xlsx
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/zipwriter
import ../../tools/xmlcmp

proc requireError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxWriteError"
  except XlsxWriteError:
    discard

proc childNames(xml: string): seq[string] =
  let doc = parseXmlString(xml)
  for child in doc:
    if child.kind == xnElement:
      result.add child.tag

proc newSample(path: string, withRows = true): void =
  var writer = openStreamingWriter(path)
  # Deliberately add the elements in the wrong order.
  writer.writeSheetElement(sekTableParts,
    "<tableParts count=\"0\"/>")
  writer.writeSheetElement(sekHyperlinks,
    "<hyperlinks><hyperlink ref=\"A1\" r:id=\"rId1\"/></hyperlinks>")
  writer.setDimension("A1:B1")
  writer.writeSheetElement(sekConditionalFormatting,
    "<conditionalFormatting sqref=\"A1\"><cfRule type=\"cellIs\" operator=\"greaterThan\">" &
    "<formula>1</formula></cfRule></conditionalFormatting>")
  writer.writeSheetElement(sekMergeCells,
    "<mergeCells count=\"1\"><mergeCell ref=\"A1:B1\"/></mergeCells>")
  writer.writeSheetElement(sekConditionalFormatting,
    "<conditionalFormatting sqref=\"B1\"><cfRule type=\"cellIs\" operator=\"lessThan\">" &
    "<formula>2</formula></cfRule></conditionalFormatting>")
  writer.writeSheetElement(sekAutoFilter,
    "<autoFilter ref=\"A1:B1\"/>")
  writer.writeSheetElement(sekSheetProtection,
    "<sheetProtection sheet=\"1\"/>")
  writer.writeSheetElement(sekPageSetup,
    "<pageSetup orientation=\"landscape\"/>")
  writer.writeSheetElement(sekCols,
    "<cols><col min=\"1\" max=\"2\" width=\"12\"/></cols>")
  writer.writeSheetElement(sekSheetFormatPr,
    "<sheetFormatPr defaultRowHeight=\"15\"/>")
  writer.writeSheetElement(sekSheetViews,
    "<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews>")
  if withRows:
    writer.writeRow(1, @[textCell("hello"), numberCell(42)])
  writer.close()

proc assertSample(path: string, withRows: bool) =
  let archive = openZip(path)
  let sheet = archive.readEntry("xl/worksheets/sheet1.xml")
  archive.close()

  let expected = if withRows:
    @["dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData",
      "sheetProtection", "autoFilter", "mergeCells", "conditionalFormatting",
      "conditionalFormatting", "hyperlinks", "pageSetup", "tableParts"]
  else:
    @["dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData",
      "sheetProtection", "autoFilter", "mergeCells", "conditionalFormatting",
      "conditionalFormatting", "hyperlinks", "pageSetup", "tableParts"]
  doAssert childNames(sheet) == expected, childNames(sheet).join(",")
  doAssert sheet.find("ref=\"A1:B1\"") >= 0
  doAssert sheet.find("<sheetData") >= 0
  if not withRows:
    doAssert sheet.find("<sheetData></sheetData>") >= 0
  else:
    doAssert sheet.find("<row r=\"1\">") >= 0
  # The resulting part is a well-formed XML document and the workbook loads.
  discard parseXmlString(sheet)
  let wb = openWorkbook(path)
  doAssert wb.sheetCount >= 1
  wb.close()

proc testOrdering() =
  let withRows = getTempDir() / "xl-schema-order-rows.xlsx"
  newSample(withRows, true)
  assertSample(withRows, true)
  removeFile(withRows)

  let empty = getTempDir() / "xl-schema-order-empty.xlsx"
  newSample(empty, false)
  assertSample(empty, false)
  removeFile(empty)

proc testParity() =
  ## Compare the generated worksheet against a document with the canonical
  ## ECMA-376 order, ignoring attribute order and formatting whitespace.
  let path = getTempDir() / "xl-schema-order-parity.xlsx"
  var writer = openStreamingWriter(path)
  writer.writeSheetElement(sekTableParts, "<tableParts count=\"0\"/>")
  writer.writeSheetElement(sekPageSetup,
    "<pageSetup orientation=\"landscape\"/>")
  writer.setDimension("A1:B1")
  writer.writeSheetElement(sekMergeCells,
    "<mergeCells count=\"1\"><mergeCell ref=\"A1:B1\"/></mergeCells>")
  writer.writeSheetElement(sekCols,
    "<cols><col min=\"1\" max=\"2\" width=\"12\"/></cols>")
  writer.writeRow(1, @[textCell("hello"), numberCell(42)])
  writer.close()

  const expected = """
    <?xml version="1.0" encoding="UTF-8" ?>
    <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
      <dimension ref="A1:B1"/>
      <cols><col min="1" max="2" width="12"/></cols>
      <sheetData>
        <row r="1">
          <c r="A1" t="inlineStr"><is><t>hello</t></is></c>
          <c r="B1"><v>42</v></c>
        </row>
      </sheetData>
      <mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>
      <pageSetup orientation="landscape"/>
      <tableParts count="0"/>
    </worksheet>
  """
  let archive = openZip(path)
  let sheet = archive.readEntry("xl/worksheets/sheet1.xml")
  archive.close()
  doAssert sameXml(parseXmlString(expected), parseXmlString(sheet)), sheet
  removeFile(path)

proc testPrefixedFragment() =
  let path = getTempDir() / "xl-schema-order-prefix.xlsx"
  var writer = openStreamingWriter(path)
  writer.writeSheetElement(sekMergeCells,
    "<x:mergeCells xmlns:x=\"http://schemas.openxmlformats.org/" &
    "spreadsheetml/2006/main\" count=\"1\">" &
    "<x:mergeCell ref=\"A1:B1\"/></x:mergeCells>")
  writer.writeRow(1, @[textCell("a")])
  writer.close()
  let archive = openZip(path)
  let sheet = archive.readEntry("xl/worksheets/sheet1.xml")
  archive.close()
  doAssert childNames(sheet) == @["sheetData", "x:mergeCells"]
  removeFile(path)

proc testValidation() =
  let path = getTempDir() / "xl-schema-order-errors.xlsx"
  var writer = openStreamingWriter(path)
  writer.writeRow(1, @[numberCell(1)])
  requireError(proc() = writer.writeSheetElement(sekCols,
    "<cols><col min=\"1\" max=\"1\"/></cols>"))
  writer.writeSheetElement(sekPageSetup, "<pageSetup orientation=\"portrait\"/>")
  requireError(proc() = writer.writeSheetElement(sekPageSetup,
    "<pageSetup orientation=\"landscape\"/>"))
  requireError(proc() = writer.writeSheetElement(sekSheetData, "<sheetData/>"))
  requireError(proc() = writer.writeSheetElement(sekMergeCells, "<cols/>"))
  requireError(proc() = writer.writeSheetElement(sekMergeCells,
    "<!DOCTYPE mergeCells>"))
  requireError(proc() = writer.writeSheetElement(sekMergeCells,
    "<mergeCells/></worksheet>"))
  writer.close()
  removeFile(path)

proc testStreamReader() =
  let path = getTempDir() / "xl-schema-order-reader.xlsx"
  newSample(path, true)
  var reader = openReader(path)
  var seen = false
  for row in reader.sheet(0).rows:
    doAssert row.number == 1
    seen = row.cell(0).value == "hello" and row.cell(1).value == "42"
  reader.close()
  doAssert seen
  removeFile(path)

testOrdering()
testParity()
testPrefixedFragment()
testValidation()
testStreamReader()
echo "tschemaorder: all worksheet ordering tests passed"
