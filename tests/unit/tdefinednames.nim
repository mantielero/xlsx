## Unit tests for Phase 5.3d defined names and rule coexistence.
##
## A streaming workbook keeps one `<definedNames>` block in `xl/workbook.xml`.
## Custom names, `_xlnm._FilterDatabase`, `_xlnm.Print_Area` and
## `_xlnm.Print_Titles` must coexist with data validation and conditional
## formatting fragments in the worksheet. Reference rewriting on insert or
## delete stays in Phase 7.

import std/[options, os, strutils]
import ../../src/xlsx
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/xmlio/spandom
import ../../src/xlsx/zipio
import ../../tools/xmlcmp

const SheetName = "O'Brien & Sons"

proc tempPath(name: string): string =
  getTempDir() / "xl-definednames-" & name & ".xlsx"

proc partText(path, part: string): string =
  let zip = openZip(path)
  defer: zip.close()
  zip.readEntry(part)

proc workbookFragment(path, name: string): string =
  let doc = parseSpandom(partText(path, "xl/workbook.xml"))
  let node = doc.root.findChild(name)
  if node == nil: "" else: doc.serializeNode(node)

proc sheetFragment(path, name: string): string =
  let doc = parseSpandom(partText(path, "xl/worksheets/sheet1.xml"))
  let node = doc.root.findChild(name)
  if node == nil: "" else: doc.serializeNode(node)

proc findName(names: seq[XlsxDefinedName], name: string): XlsxDefinedName =
  for item in names:
    if item.name == name: return item
  doAssert false, "defined name not found: " & name

proc countName(xml, name: string): int =
  result = 0
  var pos = 0
  let needle = "name=\"" & name & "\""
  while true:
    let found = xml.find(needle, pos)
    if found < 0: break
    inc result
    pos = found + needle.len

proc buildCombinedWorkbook(path: string) =
  var writer = openStreamingWriter(path, SheetName,
    XlsxWriteOptions(compression: false))
  writer.setDefinedNames(@[
    XlsxDefinedName(name: "pi", value: "3.14159"),
    XlsxDefinedName(name: "note", value: "old text"),
    XlsxDefinedName(name: "localNote", value: "sheet text", sheetIndex: 0)
  ])
  writer.setConditionalFormatting(@[XlsxConditionalFormatting(
    sqref: "A1:A10",
    rules: @[XlsxCfRule(kind: xcfCellIs, operator: xcfopGreaterThan,
                      priority: 1, dxfId: 2, formulas: @["5"])])])
  writer.setDataValidations(@[XlsxDataValidation(
    sqref: "B1:B10", kind: xdvWhole, operator: xdvoBetween,
    formula1: "1", formula2: "10")])
  writer.setAutoFilter(XlsxAutoFilter(range: XlsxCellRange(reference: "A1:C4",
    firstRow: 0, firstCol: 0, lastRow: 3, lastCol: 2)))
  writer.setPrintArea(@[XlsxCellRange(firstRow: 0, firstCol: 0,
                                     lastRow: 4, lastCol: 1)])
  writer.setPrintTitles("$1:$1", "")
  # Repeating a name replaces it in place instead of appending a duplicate.
  writer.setDefinedNames(@[XlsxDefinedName(name: "note", value: "a & b")])
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

proc testCombinedNames() =
  let path = tempPath("combined")
  buildCombinedWorkbook(path)

  let xml = workbookFragment(path, "definedNames")
  let qualified = "'O''Brien &amp; Sons'!"
  let expected = "<definedNames>" &
    "<definedName name=\"pi\">3.14159</definedName>" &
    "<definedName name=\"note\">a &amp; b</definedName>" &
    "<definedName name=\"localNote\" localSheetId=\"0\">sheet text</definedName>" &
    "<definedName name=\"_xlnm._FilterDatabase\" localSheetId=\"0\" hidden=\"1\">" &
    qualified & "$A$1:$C$4</definedName>" &
    "<definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\" hidden=\"1\">" &
    qualified & "$A$1:$B$5</definedName>" &
    "<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\" hidden=\"1\">" &
    qualified & "$1:$1</definedName></definedNames>"
  doAssert sameXml(parseXmlString(expected), parseXmlString(xml))
  for name in ["pi", "note", "localNote", "_xlnm._FilterDatabase",
               "_xlnm.Print_Area", "_xlnm.Print_Titles"]:
    doAssert countName(xml, name) == 1, "duplicate defined name: " & name

  let reader = openReader(path)
  try:
    let sheet = reader.sheet(0)
    doAssert reader.definedNames.len == 6
    doAssert sheet.definedNamesFor.len == 6
    doAssert findName(reader.definedNames, "pi").sheetIndex == -1
    doAssert findName(reader.definedNames, "note").value == "a & b"
    doAssert findName(reader.definedNames, "localNote").sheetIndex == 0
    doAssert findName(reader.definedNames, "_xlnm._FilterDatabase").hidden
    doAssert sheet.autoFilter.isSome
    doAssert sheet.autoFilter.get.range.reference == "A1:C4"
    doAssert sheet.dataValidations.len == 1
    doAssert sheet.conditionalFormatting.len == 1
    doAssert sheet.printArea.isSome
    doAssert sheet.printTitles.isSome
  finally:
    reader.close()
  removeFile(path)

proc testRuleFragments() =
  let path = tempPath("fragments")
  buildCombinedWorkbook(path)
  let formatting = sheetFragment(path, "conditionalFormatting")
  let validations = sheetFragment(path, "dataValidations")
  doAssert formatting.contains("<cfRule type=\"cellIs\" dxfId=\"2\"")
  doAssert formatting.contains("<formula>5</formula>")
  doAssert validations.contains("sqref=\"B1:B10\"")
  doAssert validations.contains("<formula2>10</formula2>")
  removeFile(path)

proc testLegacyPreservation() =
  let source = tempPath("legacy-source")
  buildCombinedWorkbook(source)
  let beforeNames = workbookFragment(source, "definedNames")
  let beforeFormatting = sheetFragment(source, "conditionalFormatting")
  let beforeValidations = sheetFragment(source, "dataValidations")

  let path = tempPath("legacy-saved")
  var workbook = openWorkbook(source)
  workbook[1]["A1"] = "changed"
  workbook.save(path)

  doAssert sameXml(parseXmlString(beforeNames),
                   parseXmlString(workbookFragment(path, "definedNames")))
  doAssert sameXml(parseXmlString(beforeFormatting),
                   parseXmlString(sheetFragment(path, "conditionalFormatting")))
  doAssert sameXml(parseXmlString(beforeValidations),
                   parseXmlString(sheetFragment(path, "dataValidations")))
  removeFile(source)
  removeFile(path)

when isMainModule:
  testCombinedNames()
  testRuleFragments()
  testLegacyPreservation()
  echo "tests/unit/tdefinednames.nim: OK"
