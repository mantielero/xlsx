## Unit tests for Phase 5.4a–5.4b tables.
##
## The streaming reader resolves worksheet table relationships and exposes the
## small `tableN.xml` parts as typed records without loading `sheetData`. The
## writer emits schema-ordered `<tableParts>`, related table parts and content
## types with XML parity against the licensed fixture. A legacy edit must leave
## the table part, its relationship and its content type untouched.

import std/[options, os, strutils]
import ../../src/xlsx
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/opc
import ../../src/xlsx/xmlio/spandom
import ../../src/xlsx/zipio
import ../../tools/xmlcmp

const TableFixture = "tests/fixtures/rust_xlsxwriter/table01.xlsx"

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string): string =
  getTempDir() / "xl-tables-" & name & ".xlsx"

proc partText(path, part: string): string =
  let zip = openZip(path)
  defer: zip.close()
  zip.readEntry(part)

proc childFragment(path, part, name: string): string =
  let doc = parseSpandom(partText(path, part))
  let node = doc.root.findChild(name)
  if node == nil: "" else: doc.serializeNode(node)

proc hasTableRelationship(path: string): bool =
  let pkg = openPackage(path)
  defer: pkg.close()
  for rel in pkg.relationships("xl/worksheets/sheet1.xml"):
    if rel.mode == tmInternal and rel.kind.endsWith("/table") and
       rel.target == "xl/tables/table1.xml":
      return true

proc tableRelationshipTargets(path: string): seq[string] =
  let pkg = openPackage(path)
  defer: pkg.close()
  for rel in pkg.relationships("xl/worksheets/sheet1.xml"):
    if rel.mode == tmInternal and rel.kind.endsWith("/table"):
      result.add rel.target

proc findName(names: seq[XlsxDefinedName], name: string): XlsxDefinedName =
  for item in names:
    if item.name == name: return item
  doAssert false, "defined name not found: " & name

proc partContentType(path, part: string): string =
  let pkg = openPackage(path)
  defer: pkg.close()
  pkg.part(part).contentType

proc tableContentType(path: string): string =
  partContentType(path, "xl/tables/table1.xml")

proc expectReadError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxXmlFormatError"
  except XlsxXmlFormatError:
    discard

proc expectWriteError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxWriteError"
  except XlsxWriteError:
    discard

proc sameTable(a, b: XlsxTable): bool =
  result = a.id == b.id and a.name == b.name and
    a.displayName == b.displayName and a.reference == b.reference and
    a.autoFilterRef == b.autoFilterRef and
    a.totalsRowShown == b.totalsRowShown and
    a.columns.len == b.columns.len and
    a.styleInfo.name == b.styleInfo.name and
    a.styleInfo.showRowStripes == b.styleInfo.showRowStripes
  if not result: return
  for i in 0 ..< a.columns.len:
    if a.columns[i].id != b.columns[i].id or
       a.columns[i].name != b.columns[i].name:
      return false

proc testFixtureRead(root: string) =
  let reader = openReader(root / TableFixture)
  try:
    let sheet = reader.sheet(0)
    doAssert sheet.tables.len == 1
    let table = sheet.tables[0]
    doAssert table.partName == "xl/tables/table1.xml"
    doAssert table.id == 1
    doAssert table.name == "Table1"
    doAssert table.displayName == "Table1"
    doAssert table.reference == "C3:F13"
    doAssert table.autoFilterRef == "C3:F13"
    doAssert not table.totalsRowShown
    doAssert not table.hasExtensions
    doAssert table.columns.len == 4
    for i, column in table.columns:
      doAssert column.id == i + 1
      doAssert column.name == "Column" & $(i + 1)
      doAssert column.totalsRowFunction == ""
      doAssert column.totalsRowLabel == ""
    doAssert table.styleInfo.name == "TableStyleMedium9"
    doAssert table.styleInfo.showRowStripes
    doAssert not table.styleInfo.showFirstColumn
    doAssert not table.styleInfo.showLastColumn
    doAssert not table.styleInfo.showColumnStripes

    var headers: seq[string] = @[]
    for row in sheet.rows:
      for column in 2 .. 5:
        let cell = row.cell(column)
        if cell.kind != sctEmpty:
          headers.add cell.value
    doAssert headers == @["Column1", "Column2", "Column3", "Column4"]
  finally:
    reader.close()

proc testMetadataOption(root: string) =
  let reader = openReader(root / TableFixture,
    XlsxReaderOptions(readSheetMetadata: false))
  try:
    doAssert reader.sheet(0).tables.len == 0
  finally:
    reader.close()

proc tableFromFixture(root: string): XlsxTable =
  let reader = openReader(root / TableFixture)
  try:
    return reader.sheet(0).tables[0]
  finally:
    reader.close()

proc testWriterParity(root: string) =
  let expected = tableFromFixture(root)
  let path = tempPath("written")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setTables(@[expected])
  writer.close()

  let source = root / TableFixture
  doAssert sameXml(parseXmlString(partText(source, "xl/tables/table1.xml")),
                   parseXmlString(partText(path, "xl/tables/table1.xml")))
  doAssert sameXml(
    parseXmlString(childFragment(source, "xl/worksheets/sheet1.xml",
                                 "tableParts")),
    parseXmlString(childFragment(path, "xl/worksheets/sheet1.xml",
                                 "tableParts")))
  doAssert hasTableRelationship(path)
  doAssert tableContentType(path) == tableContentType(source)

  let reader = openReader(path)
  try:
    let sheet = reader.sheet(0)
    doAssert sheet.tables.len == 1
    doAssert sameTable(expected, sheet.tables[0])
  finally:
    reader.close()
  removeFile(path)

proc testWriterValidation(root: string) =
  let expected = tableFromFixture(root)
  var duplicateId = expected
  duplicateId.name = "OtherTable"
  duplicateId.displayName = "OtherTable"
  var duplicateName = expected
  duplicateName.id = 2
  var badReference = expected
  badReference.id = 3
  badReference.name = "BadReference"
  badReference.displayName = "BadReference"
  badReference.reference = "A1"
  var badFilter = expected
  badFilter.id = 4
  badFilter.name = "BadFilter"
  badFilter.displayName = "BadFilter"
  badFilter.autoFilterRef = "C3"
  var badColumn = expected
  badColumn.id = 5
  badColumn.name = "BadColumn"
  badColumn.displayName = "BadColumn"
  badColumn.columns[0].id = 0
  var duplicateColumn = expected
  duplicateColumn.id = 6
  duplicateColumn.name = "DuplicateColumn"
  duplicateColumn.displayName = "DuplicateColumn"
  duplicateColumn.columns[1].name = "COLUMN1"

  let path = tempPath("invalid")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  try:
    expectWriteError(proc() = writer.setTables(@[]))
    expectWriteError(proc() = writer.setTables(@[XlsxTable()]))
    expectWriteError(proc() = writer.setTables(@[expected, duplicateId]))
    expectWriteError(proc() = writer.setTables(@[expected, duplicateName]))
    expectWriteError(proc() = writer.setTables(@[badReference]))
    expectWriteError(proc() = writer.setTables(@[badFilter]))
    expectWriteError(proc() = writer.setTables(@[badColumn]))
    expectWriteError(proc() = writer.setTables(@[duplicateColumn]))
    writer.setTables(@[expected])
    expectWriteError(proc() = writer.setTables(@[expected]))
  finally:
    writer.close()

  let reader = openReader(path)
  try:
    doAssert reader.sheet(0).tables.len == 1
  finally:
    reader.close()
  removeFile(path)

proc testMultipleTablesAndCoexistence() =
  let sales = XlsxTable(
    id: 1, name: "Sales", displayName: "Sales", reference: "A1:C4",
    autoFilterRef: "A1:C4",
    columns: @[
      XlsxTableColumn(id: 1, name: "Product"),
      XlsxTableColumn(id: 2, name: "Region"),
      XlsxTableColumn(id: 3, name: "Amount")
    ],
    styleInfo: XlsxTableStyleInfo(name: "TableStyleMedium9",
                                showRowStripes: true))
  let totals = XlsxTable(
    id: 2, name: "Totals", displayName: "Totals", reference: "E1:F4",
    columns: @[
      XlsxTableColumn(id: 1, name: "Metric"),
      XlsxTableColumn(id: 2, name: "Value")
    ],
    styleInfo: XlsxTableStyleInfo(name: "TableStyleLight1",
                                showFirstColumn: true))

  let path = tempPath("multiple")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setTables(@[sales, totals])
  writer.setAutoFilter(XlsxAutoFilter(range: XlsxCellRange(
    reference: "H1:J4", firstRow: 0, firstCol: 7, lastRow: 3, lastCol: 9)))
  writer.setDataValidations(@[XlsxDataValidation(
    sqref: "E1:E4", kind: xdvWhole, operator: xdvoBetween,
    formula1: "1", formula2: "10")])
  writer.setConditionalFormatting(@[XlsxConditionalFormatting(
    sqref: "F1:F4",
    rules: @[XlsxCfRule(kind: xcfExpression, priority: 1,
                      formulas: @["F1>0"])])])
  writer.setDefinedNames(@[XlsxDefinedName(name: "pi", value: "3.14")])
  writer.writeRow(1, @[
    textCell("Product"), textCell("Region"),
    numberCell(0, formula = "SUM(Sales[Amount])"),
    textCell("Metric"), numberCell(1), numberCell(1), textCell("note"),
    textCell("H1"), textCell("H2"), textCell("H3")
  ])
  writer.close()

  let sheetXml = partText(path, "xl/worksheets/sheet1.xml")
  let autoPos = sheetXml.find("<autoFilter")
  let formatPos = sheetXml.find("<conditionalFormatting")
  let validationPos = sheetXml.find("<dataValidations")
  let tablePos = sheetXml.find("<tableParts")
  doAssert autoPos >= 0 and autoPos < formatPos
  doAssert formatPos < validationPos and validationPos < tablePos
  doAssert childFragment(path, "xl/worksheets/sheet1.xml",
                         "tableParts").contains("r:id=\"rId1\"")
  doAssert childFragment(path, "xl/worksheets/sheet1.xml",
                         "tableParts").contains("r:id=\"rId2\"")
  doAssert tableRelationshipTargets(path) ==
    @["xl/tables/table1.xml", "xl/tables/table2.xml"]
  doAssert partContentType(path, "xl/tables/table1.xml") ==
    "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"
  doAssert partContentType(path, "xl/tables/table2.xml") ==
    "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"

  let reader = openReader(path)
  try:
    let sheet = reader.sheet(0)
    doAssert sheet.tables.len == 2
    doAssert sheet.tables[0].name == "Sales"
    doAssert sheet.tables[1].name == "Totals"
    doAssert sheet.tables[0].styleInfo.showRowStripes
    doAssert sheet.tables[1].styleInfo.showFirstColumn
    doAssert sheet.autoFilter.isSome
    doAssert sheet.autoFilter.get.range.reference == "H1:J4"
    doAssert sheet.dataValidations.len == 1
    doAssert sheet.conditionalFormatting.len == 1
    doAssert findName(reader.definedNames, "pi").value == "3.14"
    doAssert findName(reader.definedNames, "_xlnm._FilterDatabase").hidden
    var formula = ""
    for row in sheet.rows:
      if row.index == 0:
        formula = row.cell(2).formula
        break
    doAssert formula == "SUM(Sales[Amount])"
  finally:
    reader.close()

  let saved = tempPath("multiple-saved")
  var workbook = openWorkbook(path)
  workbook[1]["A1"] = "changed"
  workbook.save(saved)
  doAssert partText(saved, "xl/tables/table1.xml") ==
    partText(path, "xl/tables/table1.xml")
  doAssert partText(saved, "xl/tables/table2.xml") ==
    partText(path, "xl/tables/table2.xml")
  let reloaded = openReader(saved)
  try:
    doAssert reloaded.sheet(0).tables.len == 2
  finally:
    reloaded.close()
  removeFile(path)
  removeFile(saved)

proc testLegacyPreservation(root: string) =
  let source = root / TableFixture
  let tableBefore = partText(source, "xl/tables/table1.xml")
  let partsBefore = childFragment(source, "xl/worksheets/sheet1.xml",
                                  "tableParts")
  doAssert hasTableRelationship(source)
  let path = tempPath("legacy")
  var workbook = openWorkbook(source)
  workbook[1]["C3"] = "changed"
  workbook.save(path)

  doAssert partText(path, "xl/tables/table1.xml") == tableBefore
  doAssert sameXml(parseXmlString(partsBefore),
                   parseXmlString(childFragment(path,
                     "xl/worksheets/sheet1.xml", "tableParts")))
  doAssert hasTableRelationship(path)
  doAssert tableContentType(path) == tableContentType(source)

  let loaded = openReader(path)
  try:
    let table = loaded.sheet(0).tables[0]
    doAssert table.reference == "C3:F13"
    doAssert table.columns[0].name == "Column1"
  finally:
    loaded.close()
  removeFile(path)

proc testMalformedTable(root: string) =
  let source = root / TableFixture
  let path = tempPath("malformed")
  let pkg = openPackage(source)
  pkg.markDirty("xl/tables/table1.xml",
    "<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"" &
    " id=\"not-a-number\" name=\"Table1\" displayName=\"Table1\"" &
    " ref=\"C3:F13\"/>")
  pkg.save(path)
  pkg.close()
  expectReadError(proc() =
    let reader = openReader(path)
    defer: reader.close()
    discard reader.sheet(0).tables.len)
  removeFile(path)

when isMainModule:
  let root = repoRoot()
  testFixtureRead(root)
  testMetadataOption(root)
  testWriterParity(root)
  testWriterValidation(root)
  testMultipleTablesAndCoexistence()
  testLegacyPreservation(root)
  testMalformedTable(root)
  echo "tests/unit/ttables.nim: OK"
