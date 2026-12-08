## Unit tests for Phase 5.2c hidden rows/columns and outline metadata.
##
## The streaming reader exposes `collapsed`, `XlsxOutlinePr` and
## `XlsxSheetFormatPr`; the writer adds typed helpers over `sekSheetPr`,
## `sekSheetFormatPr`, `sekCols` and row options. The legacy API gains typed
## accessors that keep `<outlinePr>` in the DOM.

import std/[os, strutils]
import ../../src/xlsx
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/zipio

const
  HideUnhide = "tests/fixtures/closedxml/HideUnhide.xlsx"
  Sample = "tests/fixtures/openpyxl/sample.xlsx"
  DateFixture = "tests/fixtures/calamine/date.xlsx"

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string): string =
  getTempDir() / "xl-outline-" & name & ".xlsx"

proc partText(path, part: string): string =
  let zip = openZip(path)
  defer: zip.close()
  zip.readEntry(part)

proc expectWriteError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxWriteError"
  except XlsxWriteError:
    discard

proc testFixtureReads(root: string) =
  block:
    let reader = openReader(root / HideUnhide)
    try:
      let sheet = reader.sheet(0)
      doAssert sheet.outlinePr.summaryBelow
      doAssert sheet.outlinePr.summaryRight
      doAssert not sheet.outlinePr.applyStyles
      doAssert sheet.sheetFormatPr.defaultRowHeight == 15
      doAssert sheet.columns.len == 3
      doAssert sheet.columns[0].hidden
      doAssert not sheet.columns[1].hidden
      doAssert sheet.columns[2].hidden
      var index = 0
      for row in sheet.rows:
        if index == 0 or index == 2:
          doAssert row.hidden
        elif index == 1:
          doAssert not row.hidden
        inc index
      doAssert index == 3
    finally:
      reader.close()

  block:
    let reader = openReader(root / Sample)
    try:
      let sheet = reader.sheet(0)
      doAssert sheet.sheetFormatPr.defaultRowHeight == 15
      doAssert sheet.sheetFormatPr.outlineLevelRow == 1
      var found = false
      for row in sheet.rows:
        if row.index == 5:
          doAssert row.hidden
          doAssert row.outlineLevel == 1
          found = true
      doAssert found
    finally:
      reader.close()

  block:
    let reader = openReader(root / DateFixture)
    try:
      let sheet = reader.sheet(0)
      doAssert sheet.sheetFormatPr.defaultRowHeight == 12.8
      doAssert sheet.sheetFormatPr.outlineLevelRow == 0
      doAssert sheet.sheetFormatPr.outlineLevelCol == 0
      doAssert sheet.columns.len >= 1
      doAssert not sheet.columns[0].hidden
      doAssert sheet.columns[0].outlineLevel == 0
      doAssert not sheet.columns[0].collapsed
      var count = 0
      for row in sheet.rows:
        doAssert not row.hidden
        doAssert row.outlineLevel == 0
        doAssert not row.collapsed
        inc count
        if count >= 3: break
      doAssert count == 3
    finally:
      reader.close()

proc testWriterRoundTrip() =
  let outline = XlsxOutlinePr(summaryBelow: false, applyStyles: true)
  let formatPr = XlsxSheetFormatPr(defaultRowHeight: 16.5,
    outlineLevelRow: 1, outlineLevelCol: 2)
  let columns = @[
    XlsxColumnRange(first: 0, last: 0, width: 12.5, hidden: true,
                  outlineLevel: 0, collapsed: true),
    XlsxColumnRange(first: 1, last: 1, width: 20.0, outlineLevel: 1),
    XlsxColumnRange(first: 2, last: 2, hidden: true)
  ]

  let path = tempPath("typed")
  var writer = openStreamingWriter(path, "Outline",
    XlsxWriteOptions(compression: false))
  writer.setOutlinePr(outline)
  writer.setSheetFormatPr(formatPr)
  writer.setColumns(columns)
  writer.writeRow(1, @[numberCell(1)],
    XlsxWriteRowOptions(hidden: true, outlineLevel: 0, collapsed: true))
  writer.writeRow(2, @[numberCell(2)],
    XlsxWriteRowOptions(outlineLevel: 1))
  writer.close()

  let xml = partText(path, "xl/worksheets/sheet1.xml")
  doAssert xml.contains("<sheetPr><outlinePr summaryBelow=\"0\" applyStyles=\"1\"/></sheetPr>")
  doAssert xml.contains("<sheetFormatPr defaultRowHeight=\"16.5\" outlineLevelRow=\"1\" outlineLevelCol=\"2\"/>")
  doAssert xml.contains("<col min=\"1\" max=\"1\" width=\"12.5\" customWidth=\"1\" hidden=\"1\" outlineLevel=\"0\" collapsed=\"1\"/>")
  doAssert xml.contains("<row r=\"1\" hidden=\"1\" outlineLevel=\"0\" collapsed=\"1\">")
  doAssert xml.contains("<row r=\"2\" outlineLevel=\"1\">")

  let reader = openReader(path)
  try:
    let sheet = reader.sheet(0)
    doAssert sheet.outlinePr == outline
    doAssert sheet.sheetFormatPr == formatPr
    doAssert sheet.columns == columns
    var rows: seq[XlsxStreamRow] = @[]
    for row in sheet.rows: rows.add row
    doAssert rows.len == 2
    doAssert rows[0].hidden
    doAssert rows[0].outlineLevel == 0
    doAssert rows[0].collapsed
    doAssert not rows[1].hidden
    doAssert rows[1].outlineLevel == 1
    doAssert not rows[1].collapsed
  finally:
    reader.close()
  removeFile(path)

proc testWidthsCompatibility() =
  let path = tempPath("widths")
  var writer = openStreamingWriter(path, "Widths",
    XlsxWriteOptions(compression: false))
  writer.setColumnWidths(@[12.5, 12.5, 20.0])
  writer.writeRow(1, @[numberCell(1)], 18.0)
  writer.close()
  let xml = partText(path, "xl/worksheets/sheet1.xml")
  doAssert xml.contains("<col min=\"1\" max=\"2\" width=\"12.5\" customWidth=\"1\"/>")
  doAssert xml.contains("<col min=\"3\" max=\"3\" width=\"20.0\" customWidth=\"1\"/>")
  doAssert xml.contains("<row r=\"1\" ht=\"18.0\" customHeight=\"1\">")
  removeFile(path)

proc testValidation() =
  let path = tempPath("invalid")
  var writer = openStreamingWriter(path, "Invalid",
    XlsxWriteOptions(compression: false))
  try:
    expectWriteError(proc() = writer.setColumns(@[XlsxColumnRange(first: -1,
      last: 0)]))
    expectWriteError(proc() = writer.setColumns(@[XlsxColumnRange(first: 2,
      last: 1)]))
    expectWriteError(proc() = writer.setColumns(@[XlsxColumnRange(first: 0,
      last: 0, width: 300.0)]))
    expectWriteError(proc() = writer.setColumns(@[XlsxColumnRange(first: 0,
      last: 0, outlineLevel: 8)]))
    var formatPr: XlsxSheetFormatPr
    formatPr.defaultRowHeight = 500.0
    expectWriteError(proc() = writer.setSheetFormatPr(formatPr))
    formatPr = XlsxSheetFormatPr(outlineLevelCol: 9)
    expectWriteError(proc() = writer.setSheetFormatPr(formatPr))
    expectWriteError(proc() = writer.writeRow(1, @[numberCell(1)],
      XlsxWriteRowOptions(outlineLevel: 9)))
    writer.writeRow(1, @[numberCell(1)])
    expectWriteError(proc() = writer.setOutlinePr(XlsxOutlinePr()))
  finally:
    writer.close()
  removeFile(path)

proc testLegacy(root: string) =
  let source = root / HideUnhide
  let path = tempPath("legacy")
  var workbook = openWorkbook(source)
  var sheet = workbook[1]
  sheet["A1"] = "changed"
  sheet.row(2).outlineLevel = 2
  sheet.row(2).collapsed = true
  sheet.col(2).outlineLevel = 1
  sheet.col(2).collapsed = true
  workbook.save(path)

  let xml = partText(path, "xl/worksheets/sheet1.xml")
  doAssert xml.contains("outlinePr")
  doAssert xml.contains("outlineLevel=\"2\"")
  doAssert xml.contains("collapsed=\"1\"")

  let loaded = openWorkbook(path)
  let restored = loaded[1]
  doAssert restored.row(2).outlineLevel == 2
  doAssert restored.row(2).collapsed
  doAssert restored.col(2).outlineLevel == 1
  doAssert restored.col(2).collapsed
  doAssert restored.row(1).hidden

when isMainModule:
  let root = repoRoot()
  testFixtureReads(root)
  testWriterRoundTrip()
  testWidthsCompatibility()
  testValidation()
  testLegacy(root)
  echo "tests/unit/thiddenoutline.nim: OK"
