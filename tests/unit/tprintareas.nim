## Unit tests for Phase 5.2e print areas and print titles.
##
## The streaming reader exposes sheet-scoped `_xlnm.Print_Area` and
## `_xlnm.Print_Titles` as typed views while keeping the raw defined names.
## The writer emits both built-in names in `xl/workbook.xml`, together with
## `_xlnm._FilterDatabase` and caller-supplied names.

import std/[options, os, strutils]
import ../../src/xlsx
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/xmlio/spandom
import ../../src/xlsx/zipio
import ../../tools/xmlcmp

const
  HiddenSheets = "tests/fixtures/openpyxl/hidden_sheets.xlsx"
  SheetName = "O'Brien & Sons"

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string): string =
  getTempDir() / "xl-printareas-" & name & ".xlsx"

proc partText(path, part: string): string =
  let zip = openZip(path)
  defer: zip.close()
  zip.readEntry(part)

proc workbookFragment(path, name: string): string =
  let doc = parseSpandom(partText(path, "xl/workbook.xml"))
  let node = doc.root.findChild(name)
  if node == nil: "" else: doc.serializeNode(node)

proc findName(names: seq[XlsxDefinedName], name: string): XlsxDefinedName =
  for item in names:
    if item.name == name: return item
  doAssert false, "defined name not found: " & name

proc expectWriteError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxWriteError"
  except XlsxWriteError:
    discard

proc testFixtureRead(root: string) =
  let reader = openReader(root / HiddenSheets)
  try:
    doAssert reader.sheet(0).printArea.isSome
    doAssert reader.sheet(0).printTitles.isSome
    let area = reader.sheet(0).printArea.get
    doAssert area.value == "Sheet!$A$1:$D$5,Sheet!$B$9:$F$14"
    doAssert area.ranges.len == 2
    doAssert area.ranges[0].firstRow == 0
    doAssert area.ranges[0].firstCol == 0
    doAssert area.ranges[0].lastRow == 4
    doAssert area.ranges[0].lastCol == 3
    doAssert area.ranges[1].firstRow == 8
    doAssert area.ranges[1].firstCol == 1
    doAssert area.ranges[1].lastRow == 13
    doAssert area.ranges[1].lastCol == 5

    let titles = reader.sheet(0).printTitles.get
    doAssert titles.value == "Sheet!$1:$1"
    doAssert titles.rows == @["$1:$1"]
    doAssert titles.columns.len == 0

    doAssert reader.definedNames.len == 4
    doAssert findName(reader.definedNames, "pi").value == "41699"
    doAssert not reader.sheet(1).printArea.isSome
    doAssert not reader.sheet(1).printTitles.isSome
  finally:
    reader.close()

proc testWriterRoundTrip() =
  let path = tempPath("typed")
  var writer = openStreamingWriter(path, SheetName,
    XlsxWriteOptions(compression: false))
  writer.setPrintArea(@[
    XlsxCellRange(firstRow: 0, firstCol: 0, lastRow: 4, lastCol: 3),
    XlsxCellRange(firstRow: 8, firstCol: 1, lastRow: 13, lastCol: 5)
  ])
  writer.setPrintTitles("$1:$2", "$A:$C")
  writer.setDefinedNames(@[
    XlsxDefinedName(name: "pi", value: "41699"),
    XlsxDefinedName(name: "note", value: "a & b", sheetIndex: 0, hidden: true)
  ])
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

  let xml = workbookFragment(path, "definedNames")
  doAssert xml.contains("'O''Brien &amp; Sons'!$A$1:$D$5")
  let expected = "<definedNames>" &
    "<definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\" hidden=\"1\">" &
    "'O''Brien &amp; Sons'!$A$1:$D$5," &
    "'O''Brien &amp; Sons'!$B$9:$F$14</definedName>" &
    "<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\" hidden=\"1\">" &
    "'O''Brien &amp; Sons'!$1:$2," &
    "'O''Brien &amp; Sons'!$A:$C</definedName>" &
    "<definedName name=\"pi\">41699</definedName>" &
    "<definedName name=\"note\" localSheetId=\"0\" hidden=\"1\">" &
    "a &amp; b</definedName></definedNames>"
  doAssert sameXml(parseXmlString(expected), parseXmlString(xml))

  let generated = openReader(path)
  try:
    let sheet = generated.sheet(0)
    doAssert sheet.printArea.isSome
    doAssert sheet.printTitles.isSome
    let area = sheet.printArea.get
    doAssert area.ranges.len == 2
    doAssert area.ranges[0].lastRow == 4
    doAssert area.ranges[0].lastCol == 3
    doAssert area.ranges[1].firstRow == 8
    doAssert area.ranges[1].lastCol == 5
    let titles = sheet.printTitles.get
    doAssert titles.rows == @["$1:$2"]
    doAssert titles.columns == @["$A:$C"]
    doAssert findName(generated.definedNames, "pi").sheetIndex == -1
    doAssert findName(generated.definedNames, "note").value == "a & b"
    doAssert findName(generated.definedNames, "_xlnm.Print_Area").hidden
  finally:
    generated.close()
  removeFile(path)

proc testAutoFilterCoexistence() =
  let path = tempPath("filter")
  var writer = openStreamingWriter(path, "Coexist",
    XlsxWriteOptions(compression: false))
  writer.setAutoFilter(XlsxAutoFilter(range: XlsxCellRange(reference: "A1:C4",
    firstRow: 0, firstCol: 0, lastRow: 3, lastCol: 2)))
  writer.setPrintArea(@[XlsxCellRange(firstRow: 0, firstCol: 0,
                                     lastRow: 3, lastCol: 2)])
  writer.setPrintTitles("$1:$1", "")
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

  let generated = openReader(path)
  try:
    doAssert generated.definedNames.len == 3
    discard findName(generated.definedNames, "_xlnm._FilterDatabase")
    discard findName(generated.definedNames, "_xlnm.Print_Area")
    discard findName(generated.definedNames, "_xlnm.Print_Titles")
    doAssert generated.sheet(0).printArea.isSome
    doAssert generated.sheet(0).printTitles.isSome
  finally:
    generated.close()
  removeFile(path)

proc testValidation() =
  let path = tempPath("invalid")
  var writer = openStreamingWriter(path, "Invalid",
    XlsxWriteOptions(compression: false))
  try:
    expectWriteError(proc() = writer.setPrintArea(@[]))
    expectWriteError(proc() = writer.setPrintArea(@[
      XlsxCellRange(firstRow: -1, firstCol: 0, lastRow: 1, lastCol: 1)]))
    expectWriteError(proc() = writer.setPrintArea(@[
      XlsxCellRange(firstRow: 2, firstCol: 0, lastRow: 1, lastCol: 1)]))
    expectWriteError(proc() = writer.setPrintTitles("1:1", ""))
    expectWriteError(proc() = writer.setPrintTitles("$1:$A", ""))
    expectWriteError(proc() = writer.setPrintTitles("$A:$1", ""))
    expectWriteError(proc() = writer.setPrintTitles("$1048577:$1048577", ""))
    expectWriteError(proc() = writer.setPrintTitles("", ""))
    expectWriteError(proc() = writer.setDefinedNames(@[
      XlsxDefinedName(name: "", value: "1")]))
    expectWriteError(proc() = writer.setDefinedNames(@[
      XlsxDefinedName(name: "bad", value: "", sheetIndex: 0)]))
    expectWriteError(proc() = writer.setDefinedNames(@[
      XlsxDefinedName(name: "bad", value: "1", sheetIndex: 2)]))
    writer.writeRow(1, @[numberCell(1)])
  finally:
    writer.close()
  removeFile(path)

proc testLegacyPreservation(root: string) =
  let source = root / HiddenSheets
  let before = workbookFragment(source, "definedNames")
  let path = tempPath("legacy")
  var workbook = openWorkbook(source)
  workbook[1]["A1"] = "changed"
  workbook.save(path)

  doAssert sameXml(parseXmlString(before),
                   parseXmlString(workbookFragment(path, "definedNames")))
  let loaded = openWorkbook(path)
  doAssert loaded[1]["A1"].value.asString == "changed"
  removeFile(path)

when isMainModule:
  let root = repoRoot()
  testFixtureRead(root)
  testWriterRoundTrip()
  testAutoFilterCoexistence()
  testValidation()
  testLegacyPreservation(root)
  echo "tests/unit/tprintareas.nim: OK"
