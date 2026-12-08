## Unit tests for Phase 5.2a sheet views and panes.
##
## The streaming reader exposes typed `sheetView`, `pane` and `selection`
## metadata, while the writer emits the same elements in ECMA-376 order. Tests
## cover the frozen-pane openpyxl fixture, split panes, the `freezePanes`
## helper and validation of write ordering.

import std/os
import ../../src/xlsx
import ../../src/xlsx/xmlio/spandom
import ../../src/xlsx/zipio
import ../../tools/xmlcmp

const
  Sample = "tests/fixtures/openpyxl/sample.xlsx"
  DateFixture = "tests/fixtures/calamine/date.xlsx"

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string): string =
  getTempDir() / "xl-views-" & name & ".xlsx"

proc sheetViewsXml(path: string; part = "xl/worksheets/sheet1.xml"): string =
  let zip = openZip(path)
  defer: zip.close()
  let doc = parseSpandom(zip.readEntry(part))
  let node = doc.root.findChild("sheetViews")
  if node == nil: "" else: doc.serializeNode(node)

proc expectWriteError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxWriteError"
  except XlsxWriteError:
    discard

proc testSample(root: string) =
  let source = root / Sample
  var view: XlsxSheetView
  let reader = openReader(source)
  try:
    doAssert reader.sheet(0).views.len == 1
    view = reader.sheet(0).views[0]
    doAssert not view.showGridLines
    doAssert view.tabSelected
    doAssert view.workbookViewId == 0
    doAssert view.pane.state == xpsFrozen
    doAssert view.pane.xSplit < 0
    doAssert view.pane.ySplit == 3
    doAssert view.pane.topLeftCell == "A4"
    doAssert view.pane.activePane == xppBottomLeft
    doAssert view.selections.len == 1
    doAssert view.selections[0].pane == xppBottomLeft
    doAssert view.selections[0].hasPane
    doAssert view.selections[0].activeCell == ""
    doAssert view.selections[0].sqref == ""
  finally:
    reader.close()

  let path = tempPath("sample")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.writeSheetViews(@[view])
  writer.writeRow(1, @[textCell("view parity")])
  writer.close()

  doAssert sameXml(parseXmlString(sheetViewsXml(source)),
                   parseXmlString(sheetViewsXml(path)))

  block:
    let generated = openReader(path)
    try:
      doAssert generated.sheet(0).views.len == 1
      let actual = generated.sheet(0).views[0]
      doAssert actual.showGridLines == view.showGridLines
      doAssert actual.tabSelected == view.tabSelected
      doAssert actual.workbookViewId == view.workbookViewId
      doAssert actual.pane == view.pane
      doAssert actual.selections == view.selections
    finally:
      generated.close()
  removeFile(path)

proc testFreezeHelper() =
  let path = tempPath("freeze")
  var writer = openStreamingWriter(path, "Frozen",
    XlsxWriteOptions(compression: false))
  writer.freezePanes(rows = 2, columns = 1, topLeftCell = "B3")
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

  let reader = openReader(path)
  try:
    doAssert reader.sheet(0).views.len == 1
    let view = reader.sheet(0).views[0]
    doAssert view.pane.state == xpsFrozen
    doAssert view.pane.xSplit == 1
    doAssert view.pane.ySplit == 2
    doAssert view.pane.topLeftCell == "B3"
    doAssert view.pane.activePane == xppBottomRight
    doAssert view.selections.len == 1
    doAssert view.selections[0].pane == xppBottomRight
    doAssert view.selections[0].hasPane
  finally:
    reader.close()
  removeFile(path)

proc testSplitPanes() =
  var view: XlsxSheetView
  view.workbookViewId = 0
  view.pane = XlsxPane(
    xSplit: 2.5, ySplit: 1.5, topLeftCell: "C2",
    activePane: xppBottomRight, state: xpsSplit)
  view.selections.add XlsxSelection(
    pane: xppBottomRight, hasPane: true,
    activeCell: "C2", sqref: "C2:D9")
  view.selections.add XlsxSelection(
    pane: xppTopRight, hasPane: true,
    activeCell: "C1", sqref: "C1")

  let path = tempPath("split")
  var writer = openStreamingWriter(path, "Split",
    XlsxWriteOptions(compression: false))
  writer.writeSheetViews(@[view])
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

  let reader = openReader(path)
  try:
    doAssert reader.sheet(0).views.len == 1
    let actual = reader.sheet(0).views[0]
    doAssert actual.pane == view.pane
    doAssert actual.selections == view.selections
  finally:
    reader.close()
  removeFile(path)

proc testDateFixture(root: string) =
  let reader = openReader(root / DateFixture)
  try:
    doAssert reader.sheet(0).views.len == 1
    let view = reader.sheet(0).views[0]
    doAssert view.showGridLines
    doAssert view.showRowColHeaders
    doAssert view.showZeros
    doAssert view.tabSelected
    doAssert view.view == "normal"
    doAssert view.topLeftCell == "A1"
    doAssert view.colorId == 64
    doAssert view.zoomScale == 100
    doAssert view.zoomScaleNormal == 100
    doAssert view.zoomScalePageLayoutView == 100
    doAssert view.selections.len == 1
    doAssert view.selections[0].activeCell == "A4"
    doAssert view.selections[0].sqref == "A4"
  finally:
    reader.close()

proc testValidation() =
  let path = tempPath("invalid")
  var writer = openStreamingWriter(path, "Invalid",
    XlsxWriteOptions(compression: false))
  try:
    expectWriteError(proc() = writer.freezePanes())
    expectWriteError(proc() = writer.freezePanes(rows = -1))
    writer.writeRow(1, @[numberCell(1)])
    expectWriteError(proc() = writer.freezePanes(rows = 1))
  finally:
    writer.close()
  removeFile(path)

when isMainModule:
  let root = repoRoot()
  testSample(root)
  testFreezeHelper()
  testSplitPanes()
  testDateFixture(root)
  testValidation()
  echo "tests/unit/tviews.nim: OK"
