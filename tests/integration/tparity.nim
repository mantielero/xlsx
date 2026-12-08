## XML parity tests for the constant-memory writer (Phase 3, task 3.6).
##
## Every case writes the same dataset as an Excel-authored fixture and compares
## the generated XML with the fixture XML through the Phase 0 harness in
## `tools/xmlcmp.nim`. Fixtures contain parts the writer does not create yet
## (themes, calc chains, views, page margins, custom metadata), so both documents
## are projected onto the subset of elements and attributes the writer owns.
## Numeric text is canonicalised with the writer's own round-trip formatter and
## shared-string indices are resolved to text, because Excel and the writer use
## different lexical forms and different insertion orders. See `tests/PARITY.md`.

import std/[algorithm, os, options, strtabs, strutils, tables, xmltree]
import ../../src/xlsx
import ../../src/xlsx/zipio
import ../../src/xlsx/writer/numbers
import ../../tools/xmlcmp

const
  FixturesDir = "tests/fixtures"
  WrittenParts = @[
    "/xl/workbook.xml", "/xl/worksheets/sheet1.xml", "/xl/styles.xml",
    "/docProps/core.xml", "/docProps/app.xml"]
  FontChildren = @["name", "charset", "sz", "b", "i", "strike", "u",
                   "vertAlign", "color"]

type
  SheetProjection = object
    ## Selects the worksheet children and cell attributes that are compared.
    elements: seq[string] = @["dimension", "sheetData"]
    cellAttrs: seq[string] = @["r", "t"]
    keepFormulaAttrs: bool = false
    resolveStrings: bool = true
    canonicalNumbers: bool = true
    dropEmptyCells: bool = false
    dropAttrs: seq[string] = @[]
    maxPerElement: int = 0
      ## Zero keeps every selected element; positive values keep only the first
      ## N occurrences (used when a fixture repeats a rule type).

proc fixturePath(name: string): string =
  FixturesDir / name

proc tempPath(name: string): string =
  getTempDir() / ("xl-parity-" & name & "-" & $getCurrentProcessId() & ".xlsx")

proc readPart(path, part: string): string =
  let archive = openZip(path)
  try:
    result = archive.readEntry(part)
  finally:
    archive.close()

proc localNameOf(name: string): string =
  let colon = name.rfind(':')
  if colon >= 0: name[colon + 1 .. ^1] else: name

proc localName(node: XmlNode): string =
  localNameOf(node.tag)

proc attributeTable(node: XmlNode): StringTableRef =
  result = newStringTable(modeCaseSensitive)
  if node.attrs != nil:
    for key, value in node.attrs:
      result[localNameOf(key)] = value

proc attrValue(node: XmlNode, name: string): string =
  let attributes = node.attributeTable()
  if attributes.hasKey(name): attributes[name] else: ""

proc elementText(node: XmlNode): string =
  for child in node:
    if child.kind in {xnText, xnVerbatimText, xnCData, xnEntity}:
      result.add child.text

proc canonicalNumber(text: string): string =
  try:
    formatNumber(parseFloat(text))
  except ValueError, OverflowDefect:
    text

proc makeInlineString(text: string): XmlNode =
  let value = newElement("t")
  value.add newText(text)
  result = newElement("is")
  result.add value

proc projectedAttributes(node: XmlNode, options: SheetProjection): XmlAttributes =
  let name = localName(node)
  let attributes = node.attributeTable()
  var allowed: seq[string] = @[]
  case name
  of "c": allowed = options.cellAttrs
  of "row": allowed = @["r"]
  of "f":
    if not options.keepFormulaAttrs:
      return nil
  else: discard

  for key, value in attributes:
    if key in options.dropAttrs:
      continue
    if allowed.len > 0 and key notin allowed:
      continue
    if result == nil:
      result = newStringTable(modeCaseSensitive)
    result[key] = if key == "val": canonicalNumber(value) else: value

proc projectNode(node: XmlNode, options: SheetProjection,
                 sst: seq[string], numeric: bool): XmlNode =
  if node.kind != xnElement:
    if node.kind in {xnText, xnVerbatimText, xnCData}:
      if node.text.strip().len > 0 or numeric:
        return newText(node.text)
    return nil

  let name = localName(node)
  if name == "c" and options.dropEmptyCells:
    var hasChild = false
    for child in node:
      if child.kind == xnElement:
        hasChild = true
        break
    if not hasChild:
      return nil

  var children: seq[XmlNode] = @[]
  if name == "c":
    let cellType = attrValue(node, "t")
    if options.resolveStrings and cellType == "s":
      var index = -1
      for child in node:
        if child.kind == xnElement and localName(child) == "v":
          index = parseInt(child.elementText())
          break
      let text = if index >= 0 and index < sst.len: sst[index] else: ""
      children.add makeInlineString(text)
    else:
      for child in node:
        let projected = projectNode(child, options, sst,
          cellType == "" or cellType == "n")
        if projected != nil:
          children.add projected
  elif name == "v" and numeric and options.canonicalNumbers:
    children.add newText(canonicalNumber(node.elementText()))
  else:
    for child in node:
      let projected = projectNode(child, options, sst, false)
      if projected != nil:
        children.add projected

  result = newXmlTree(name, children, node.projectedAttributes(options))
  if name == "c" and options.resolveStrings and attrValue(node, "t") == "s" and
     result.attrs != nil:
    result.attrs["t"] = "inlineStr"

proc projectSheet(xml: string, sst: seq[string],
                  options = SheetProjection()): XmlNode =
  let root = parseXmlString(xml)
  var children: seq[XmlNode] = @[]
  var counts: Table[string, int]
  for child in root:
    if child.kind != xnElement or child.localName notin options.elements:
      continue
    let name = child.localName
    if options.maxPerElement > 0 and counts.getOrDefault(name) >= options.maxPerElement:
      continue
    let projected = projectNode(child, options, sst, false)
    if projected != nil:
      children.add projected
      counts[name] = counts.getOrDefault(name) + 1
  result = newXmlTree("worksheet", children)

proc projectChildren(xml, rootName: string, wanted: seq[string],
                     dropAttrs: seq[string] = @[]): XmlNode =
  let root = parseXmlString(xml)
  var options = SheetProjection()
  options.dropAttrs = dropAttrs
  var children: seq[XmlNode] = @[]
  for child in root:
    if child.kind == xnElement and child.localName in wanted:
      let projected = projectNode(child, options, @[], false)
      if projected != nil:
        children.add projected
  result = newXmlTree(rootName, children)

proc sharedStringTexts(xml: string): seq[string] =
  let root = parseXmlString(xml)
  for child in root:
    if child.kind != xnElement or child.localName != "si":
      continue
    var text = ""
    for node in child:
      if node.kind == xnElement and node.localName == "t":
        text.add node.elementText()
    result.add text

proc projectSharedStrings(xml: string): XmlNode =
  projectChildren(xml, "sst", @["si"])

proc requireSame(label: string, expected, actual: XmlNode) =
  let differences = compareXml(expected, actual)
  doAssert differences.len == 0,
    label & " differs:\n" & differences.join("\n") &
    "\nexpected: " & $expected & "\nactual: " & $actual

proc testBooleanCells() =
  let fixture = fixturePath("libxlsxwriter/types02.xlsx")
  let expected = projectSheet(readPart(fixture, "xl/worksheets/sheet1.xml"), @[])
  let path = tempPath("booleans")
  var writer = openStreamingWriter(path)
  writer.setDimension("A1:A2")
  writer.writeRow(1, @[boolCell(true)])
  writer.writeRow(2, @[boolCell(false)])
  writer.close()
  let actual = projectSheet(readPart(path, "xl/worksheets/sheet1.xml"), @[])
  requireSame("boolean cells", expected, actual)
  removeFile(path)

proc testErrorAndFormulaCells() =
  let fixture = fixturePath("calamine/errors.xlsx")
  let expected = projectSheet(readPart(fixture, "xl/worksheets/sheet1.xml"), @[])
  let path = tempPath("errors")
  var writer = openStreamingWriter(path)
  writer.setDimension("A1:A20")
  let formulas = [
    ("5/0", "#DIV/0!"), ("A0", "#NAME?"),
    ("AVERAGE(\"a\",\"b\")", "#VALUE!"), ("A1:B1 D1:D9", "#NULL!"),
    ("[1]Feuil8!A1", "#REF!"), ("SQRT(-4)", "#NUM!"),
    ("VLOOKUP(B1,B1,B1,3)", "#N/A")]
  for rowNumber, item in formulas:
    writer.writeRow(rowNumber + 1, @[XlsxWriteCell(kind: wckError,
      text: item[1], formula: item[0])])
  writer.writeRow(20, @[])
  writer.close()
  let actual = projectSheet(readPart(path, "xl/worksheets/sheet1.xml"), @[])
  requireSame("error and formula cells", expected, actual)
  removeFile(path)

proc testArrayFormulaText() =
  let fixture = fixturePath("rust_xlsxwriter/array_formula01.xlsx")
  let expected = projectSheet(readPart(fixture, "xl/worksheets/sheet1.xml"), @[])
  let path = tempPath("array-formula")
  var writer = openStreamingWriter(path)
  writer.setDimension("A1:C3")
  for rowNumber in 1 .. 3:
    var cells: seq[XlsxWriteCell] = @[]
    for column in 1 .. 3:
      let formula = if rowNumber == 1 and column == 1:
        "SUM(B1:C1*B2:C2)" else: ""
      cells.add numberCell(0, formula = formula)
    writer.writeRow(rowNumber, cells)
  writer.close()
  let actual = projectSheet(readPart(path, "xl/worksheets/sheet1.xml"), @[])
  requireSame("array formula text", expected, actual)
  removeFile(path)

proc testSharedStringsAndTableParts() =
  let fixture = fixturePath("rust_xlsxwriter/table01.xlsx")
  let sst = sharedStringTexts(readPart(fixture, "xl/sharedStrings.xml"))
  var options = SheetProjection()
  options.elements = @["dimension", "sheetData", "tableParts"]
  let expected = projectSheet(
    readPart(fixture, "xl/worksheets/sheet1.xml"), sst, options)
  let path = tempPath("table")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(stringMode: wsmSharedTemp))
  writer.setDimension("C3:F3")
  writer.writeSheetElement(sekTableParts,
    "<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts>")
  writer.beginRow(3)
  writer.writeCell(3, textCell("Column1"))
  writer.writeCell(4, textCell("Column2"))
  writer.writeCell(5, textCell("Column3"))
  writer.writeCell(6, textCell("Column4"))
  writer.endRow()
  writer.close()
  let actualSheet = readPart(path, "xl/worksheets/sheet1.xml")
  let generatedSst = sharedStringTexts(readPart(path, "xl/sharedStrings.xml"))
  requireSame("shared string cells and tableParts", expected,
              projectSheet(actualSheet, generatedSst, options))
  requireSame("sharedStrings entries",
              projectSharedStrings(readPart(fixture, "xl/sharedStrings.xml")),
              projectSharedStrings(readPart(path, "xl/sharedStrings.xml")))
  removeFile(path)

proc testNumberParity() =
  let fixture = fixturePath("calamine/strict_iso_paths.xlsx")
  let sst = sharedStringTexts(readPart(fixture, "xl/sharedStrings.xml"))
  var options = SheetProjection()
  options.cellAttrs = @["r"]
  options.dropEmptyCells = true
  let expected = projectSheet(
    readPart(fixture, "xl/worksheets/sheet1.xml"), sst, options)

  let path = tempPath("numbers")
  var reader = openReader(fixture)
  var writer = openStreamingWriter(path, "ml_out",
    XlsxWriteOptions(stringMode: wsmSharedTemp))
  writer.setDimension(reader.sheet(0).dimension.reference)
  for row in reader.sheet(0).rows:
    writer.beginRow(row.number)
    for index, cell in row.cells:
      if cell.isEmpty:
        continue
      case cell.kind
      of sctNumber, sctDate:
        writer.writeCell(index + 1, numberCell(parseFloat(cell.value)))
      of sctSharedString, sctInlineStr, sctStr, sctError:
        writer.writeCell(index + 1, textCell(cell.value))
      of sctBoolean:
        writer.writeCell(index + 1, boolCell(cell.value == "1"))
      else:
        discard
    writer.endRow()
  writer.close()
  reader.close()
  let generatedSst = sharedStringTexts(readPart(path, "xl/sharedStrings.xml"))
  let actual = projectSheet(readPart(path, "xl/worksheets/sheet1.xml"),
                            generatedSst, options)
  requireSame("numeric and shared string cells", expected, actual)
  removeFile(path)

proc projectFont(font: XmlNode): XmlNode =
  var children: seq[XmlNode] = @[]
  for child in font:
    if child.kind == xnElement and child.localName in FontChildren:
      children.add projectNode(child, SheetProjection(), @[], false)
  children.sort(proc(a, b: XmlNode): int = cmp(a.localName, b.localName))
  result = newXmlTree("font", children)

proc projectFontAt(xml: string, index: int): XmlNode =
  let root = parseXmlString(xml)
  for child in root:
    if child.kind == xnElement and child.localName == "fonts":
      var ordinal = 0
      for font in child:
        if font.kind != xnElement:
          continue
        if ordinal == index:
          return projectFont(font)
        inc ordinal
  raise newException(ValueError, "font index out of range: " & $index)

proc projectXfAt(xml: string, index: int): XmlNode =
  let root = parseXmlString(xml)
  for child in root:
    if child.kind == xnElement and child.localName == "cellXfs":
      var ordinal = 0
      for xf in child:
        if xf.kind != xnElement:
          continue
        if ordinal == index:
          var options = SheetProjection()
          options.dropAttrs = @["fontId"]
          return projectNode(xf, options, @[], false)
        inc ordinal
  raise newException(ValueError, "xf index out of range: " & $index)

proc testStyledStringCell() =
  let fixture = fixturePath("apache_poi/SampleSS.strict.xlsx")
  let sst = sharedStringTexts(readPart(fixture, "xl/sharedStrings.xml"))
  var options = SheetProjection()
  options.cellAttrs = @["r", "s"]
  let expectedSheet = projectSheet(
    readPart(fixture, "xl/worksheets/sheet1.xml"), sst, options)

  let path = tempPath("styles")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(stringMode: wsmSharedTemp))
  var redFont = Font()
  redFont.name = "Calibri"
  redFont.size = 11.0
  redFont.color = initColor("FFFF0000")
  let red = writer.registry.registerFormat(Style(font: redFont))
  writer.setDimension("A1:B4")
  writer.writeRow(1, @[textCell("Test spreadsheet")])
  writer.writeRow(2, @[textCell("2nd row"), textCell("2nd row 2nd column")])
  writer.writeRow(4, @[textCell("This one is red", style = red)])
  writer.close()
  let generatedSst = sharedStringTexts(readPart(path, "xl/sharedStrings.xml"))
  requireSame("styled string cells", expectedSheet,
              projectSheet(readPart(path, "xl/worksheets/sheet1.xml"),
                           generatedSst, options))
  requireSame("red font", projectFontAt(
      readPart(fixture, "xl/styles.xml"), 2),
    projectFontAt(readPart(path, "xl/styles.xml"), red))
  requireSame("red cell format", projectXfAt(
      readPart(fixture, "xl/styles.xml"), 1),
    projectXfAt(readPart(path, "xl/styles.xml"), red))
  removeFile(path)

proc testWorksheetElements(element: string, fragment: string,
                           fixture: string, maxPerElement = 0) =
  var options = SheetProjection()
  options.elements = @[element]
  options.maxPerElement = maxPerElement
  let expected = projectSheet(readPart(fixturePath(fixture),
    "xl/worksheets/sheet1.xml"), @[], options)
  let path = tempPath(element)
  var writer = openStreamingWriter(path)
  case element
  of "mergeCells":
    writer.writeSheetElement(sekMergeCells, fragment)
  of "dataValidations":
    writer.writeSheetElement(sekDataValidations, fragment)
  else:
    writer.writeSheetElement(sekConditionalFormatting, fragment)
  writer.close()
  requireSame(element, expected,
              projectSheet(readPart(path, "xl/worksheets/sheet1.xml"), @[],
                           options))
  removeFile(path)

proc testContentTypes(path, fixture: string) =
  let expectedRoot = parseXmlString(readPart(fixture, "[Content_Types].xml"))
  let actualRoot = parseXmlString(readPart(path, "[Content_Types].xml"))
  proc childrenOf(root: XmlNode): seq[XmlNode] =
    for child in root:
      if child.kind != xnElement:
        continue
      if child.localName == "Default" or
         (child.localName == "Override" and
          attrValue(child, "PartName") in WrittenParts):
        result.add projectNode(child, SheetProjection(), @[], false)
    result.sort(proc(a, b: XmlNode): int =
      result = cmp(a.localName, b.localName)
      if result == 0:
        result = cmp(attrValue(a, "PartName") & attrValue(a, "Extension"),
                     attrValue(b, "PartName") & attrValue(b, "Extension")))
  requireSame("content types",
    newXmlTree("Types", childrenOf(expectedRoot)),
    newXmlTree("Types", childrenOf(actualRoot)))

proc projectRelationships(xml: string, targets: seq[string]): XmlNode =
  let root = parseXmlString(xml)
  var options = SheetProjection()
  options.dropAttrs = @["Id"]
  var children: seq[XmlNode] = @[]
  for child in root:
    if child.kind == xnElement and child.localName == "Relationship" and
       attrValue(child, "Target") in targets:
      children.add projectNode(child, options, @[], false)
  children.sort(proc(a, b: XmlNode): int =
    cmp(attrValue(a, "Target"), attrValue(b, "Target")))
  result = newXmlTree("Relationships", children)

proc projectCoreProperties(xml: string): XmlNode =
  let root = parseXmlString(xml)
  var children: seq[XmlNode] = @[]
  for child in root:
    if child.kind != xnElement:
      continue
    if child.localName in @["creator", "lastModifiedBy"]:
      children.add newXmlTree(child.localName, @[])
  result = newXmlTree("coreProperties", children)

proc testPackageParts() =
  let fixture = fixturePath("libxlsxwriter/types02.xlsx")
  let path = tempPath("package")
  var writer = openStreamingWriter(path)
  writer.setDimension("A1:A2")
  writer.writeRow(1, @[boolCell(true)])
  writer.close()

  testContentTypes(path, fixture)
  requireSame("package relationships",
    projectRelationships(readPart(fixture, "_rels/.rels"),
      @["xl/workbook.xml", "docProps/core.xml", "docProps/app.xml"]),
    projectRelationships(readPart(path, "_rels/.rels"),
      @["xl/workbook.xml", "docProps/core.xml", "docProps/app.xml"]))
  requireSame("workbook sheets",
    projectChildren(readPart(fixture, "xl/workbook.xml"), "workbook",
                    @["sheets"]),
    projectChildren(readPart(path, "xl/workbook.xml"), "workbook",
                    @["sheets"]))
  requireSame("workbook relationships",
    projectRelationships(readPart(fixture, "xl/_rels/workbook.xml.rels"),
      @["worksheets/sheet1.xml", "styles.xml"]),
    projectRelationships(readPart(path, "xl/_rels/workbook.xml.rels"),
      @["worksheets/sheet1.xml", "styles.xml"]))
  requireSame("core property structure",
    projectCoreProperties(readPart(fixture, "docProps/core.xml")),
    projectCoreProperties(readPart(path, "docProps/core.xml")))
  removeFile(path)

testBooleanCells()
testErrorAndFormulaCells()
testArrayFormulaText()
testSharedStringsAndTableParts()
testNumberParity()
testStyledStringCell()
testWorksheetElements("dataValidations",
  "<dataValidations count=\"1\"><dataValidation type=\"list\" " &
  "allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" " &
  "sqref=\"C2\"><formula1>\"Foo,Bar,Baz\"</formula1></dataValidation>" &
  "</dataValidations>",
  "libxlsxwriter/data_validation01.xlsx")
testWorksheetElements("mergeCells",
  "<mergeCells count=\"17\">" &
  "<mergeCell ref=\"D89:H89\"/><mergeCell ref=\"B111:Z111\"/>" &
  "<mergeCell ref=\"D114:H114\"/><mergeCell ref=\"B132:Z132\"/>" &
  "<mergeCell ref=\"D135:H135\"/><mergeCell ref=\"B35:Z35\"/>" &
  "<mergeCell ref=\"D38:F38\"/><mergeCell ref=\"B60:Z60\"/>" &
  "<mergeCell ref=\"D63:F63\"/><mergeCell ref=\"A84:Z84\"/>" &
  "<mergeCell ref=\"B86:Z86\"/><mergeCell ref=\"G1:H1\"/>" &
  "<mergeCell ref=\"I1:J1\"/><mergeCell ref=\"A2:E2\"/>" &
  "<mergeCell ref=\"A4:Z4\"/><mergeCell ref=\"B6:Z6\"/>" &
  "<mergeCell ref=\"D9:F9\"/></mergeCells>",
  "openpyxl/sample.xlsx")
testWorksheetElements("conditionalFormatting",
  "<conditionalFormatting sqref=\"A1:A1048576\">" &
  "<cfRule type=\"colorScale\" priority=\"30\"><colorScale>" &
  "<cfvo type=\"min\"/><cfvo type=\"max\"/>" &
  "<color rgb=\"FFFF7128\"/><color rgb=\"FFFFEF9C\"/>" &
  "</colorScale></cfRule></conditionalFormatting>",
  "openpyxl/conditional_formatting.xlsx", maxPerElement = 1)
testPackageParts()
echo "tparity: all writer XML parity tests passed"
