## Unit tests for Phase 5.2b AutoFilter.
##
## There is no sheet-level autoFilter fixture in the corpus, so these tests use
## a generated reference fragment. They cover typed reads, typed writes,
## `_xlnm._FilterDatabase`, x14 extension passthrough and validation.

import std/[options, os, strutils]
import ../../src/xlsx
import ../../src/xlsx/xmlio/spandom
import ../../src/xlsx/zipio
import ../../tools/xmlcmp

const
  ReferenceFilter = """<autoFilter ref="A1:C4">""" &
    """<filterColumn colId="0" hiddenButton="1">""" &
    """<filters blank="1"><filter val="Alpha"/>""" &
    """<filter val="A&amp;B"/></filters></filterColumn>""" &
    """<filterColumn colId="2"><customFilters and="1">""" &
    """<customFilter operator="greaterThan" val="X&amp;Y"/>""" &
    """<customFilter operator="lessThan" val="20"/>""" &
    """</customFilters></filterColumn></autoFilter>"""
  Extension = """<extLst xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">""" &
    """<ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}">""" &
    """<x14:filters x14:filterId="1"/></ext></extLst>"""

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string): string =
  getTempDir() / "xl-autofilter-" & name & ".xlsx"

proc partText(path, part: string): string =
  let zip = openZip(path)
  defer: zip.close()
  zip.readEntry(part)

proc sheetElement(path, name: string): string =
  let doc = parseSpandom(partText(path, "xl/worksheets/sheet1.xml"))
  let node = doc.root.findChild(name)
  if node == nil: "" else: doc.serializeNode(node)

proc expectWriteError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxWriteError"
  except XlsxWriteError:
    discard

proc range(reference: string): XlsxCellRange =
  result.reference = reference
  result.firstRow = 0
  result.firstCol = 0
  result.lastRow = 3
  result.lastCol = 2

proc testTypedRoundTrip() =
  let rawPath = tempPath("reference")
  var raw = openStreamingWriter(rawPath, "Filtered",
    XlsxWriteOptions(compression: false))
  raw.writeSheetElement(sekAutoFilter, ReferenceFilter)
  raw.writeRow(1, @[textCell("filter")])
  raw.close()

  var filter: XlsxAutoFilter
  block:
    let reader = openReader(rawPath)
    try:
      doAssert reader.sheet(0).autoFilter.isSome
      filter = reader.sheet(0).autoFilter.get
      doAssert filter.range.reference == "A1:C4"
      doAssert filter.range.firstRow == 0
      doAssert filter.range.lastRow == 3
      doAssert filter.range.firstCol == 0
      doAssert filter.range.lastCol == 2
      doAssert not filter.disableFilter
      doAssert filter.columns.len == 2
      doAssert filter.columns[0].colId == 0
      doAssert filter.columns[0].hiddenButton
      doAssert filter.columns[0].showButton
      doAssert filter.columns[0].hasFilters
      doAssert filter.columns[0].filters.blank
      doAssert filter.columns[0].filters.values == @["Alpha", "A&B"]
      doAssert not filter.columns[0].hasCustomFilters
      doAssert filter.columns[1].colId == 2
      doAssert filter.columns[1].hasCustomFilters
      doAssert filter.columns[1].customFilters.useAnd
      doAssert filter.columns[1].customFilters.filters.len == 2
      doAssert filter.columns[1].customFilters.filters[0].operator == xfoGreaterThan
      doAssert filter.columns[1].customFilters.filters[0].value == "X&Y"
      doAssert filter.columns[1].customFilters.filters[1].operator == xfoLessThan
      doAssert filter.columns[1].customFilters.filters[1].value == "20"
    finally:
      reader.close()

  let typedPath = tempPath("typed")
  var typed = openStreamingWriter(typedPath, "Filtered",
    XlsxWriteOptions(compression: false))
  typed.setAutoFilter(filter)
  typed.writeRow(1, @[textCell("filter")])
  typed.close()

  doAssert sameXml(parseXmlString(ReferenceFilter),
                   parseXmlString(sheetElement(typedPath, "autoFilter")))
  let workbook = partText(typedPath, "xl/workbook.xml")
  doAssert workbook.contains("_xlnm._FilterDatabase")
  doAssert workbook.contains("localSheetId=\"0\" hidden=\"1\"")
  doAssert workbook.contains("'Filtered'!$A$1:$C$4")

  block:
    let reader = openReader(typedPath)
    try:
      doAssert reader.sheet(0).autoFilter.isSome
      doAssert reader.sheet(0).autoFilter.get == filter
    finally:
      reader.close()

  removeFile(rawPath)
  removeFile(typedPath)

proc testExtensionPassthrough() =
  var filter: XlsxAutoFilter
  filter.range = range("A1:B3")
  filter.range.lastRow = 2
  filter.range.lastCol = 1
  filter.extensionXml = Extension
  filter.columns.add XlsxFilterColumn(colId: 1, hasTop10: true)

  let path = tempPath("extension")
  var writer = openStreamingWriter(path, "Extended",
    XlsxWriteOptions(compression: false))
  writer.setAutoFilter(filter)
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

  let xml = sheetElement(path, "autoFilter")
  doAssert xml.contains(Extension)
  doAssert xml.contains("<top10/>")

  block:
    let reader = openReader(path)
    try:
      let actual = reader.sheet(0).autoFilter.get
      doAssert actual.hasExtensions
      doAssert actual.columns[0].hasTop10
    finally:
      reader.close()
  removeFile(path)

proc testValidation() =
  let path = tempPath("invalid")
  var writer = openStreamingWriter(path, "Invalid",
    XlsxWriteOptions(compression: false))
  try:
    expectWriteError(proc() = writer.setAutoFilter(XlsxAutoFilter()))
    var bad = XlsxAutoFilter(range: range("A1:C4"))
    bad.columns.add XlsxFilterColumn(colId: 3)
    expectWriteError(proc() = writer.setAutoFilter(bad))
    bad = XlsxAutoFilter(range: range("A1:C4"))
    bad.columns.add XlsxFilterColumn(colId: 0, hasCustomFilters: true,
      customFilters: XlsxCustomFilters(filters: @[
        XlsxCustomFilter(), XlsxCustomFilter(), XlsxCustomFilter()]))
    expectWriteError(proc() = writer.setAutoFilter(bad))
    var badExtension = XlsxAutoFilter(range: range("A1:C4"))
    badExtension.extensionXml = "<ext/>"
    expectWriteError(proc() = writer.setAutoFilter(badExtension))
    # autoFilter is buffered after sheetData, so it is legal after a row.
    writer.writeRow(1, @[numberCell(1)])
    writer.setAutoFilter(XlsxAutoFilter(range: range("A1:C4")))
    expectWriteError(proc() = writer.setAutoFilter(
      XlsxAutoFilter(range: range("A1:C4"))))
  finally:
    writer.close()
  removeFile(path)

proc testCorpusGuards(root: string) =
  let strict = openReader(root / "tests/fixtures/calamine/strict_iso_paths.xlsx")
  try:
    doAssert strict.sheet(0).autoFilter.isNone
    var found = false
    for name in strict.definedNames:
      if name.name == "_xlnm._FilterDatabase":
        found = true
    doAssert found
  finally:
    strict.close()

  let table = openReader(root / "tests/fixtures/rust_xlsxwriter/table01.xlsx")
  try:
    doAssert table.sheet(0).autoFilter.isNone
  finally:
    table.close()

when isMainModule:
  let root = repoRoot()
  testTypedRoundTrip()
  testExtensionPassthrough()
  testValidation()
  testCorpusGuards(root)
  echo "tests/unit/tautofilter.nim: OK"
