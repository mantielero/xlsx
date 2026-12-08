## Verify that the public entry point under `src/` exports the public API.

import std/[os, options, times]
import ../../src/xlsx
import ../../src/xlsx/book/bookapi as bookapi

proc main() =
  let path = getTempDir() / "xl-src-entry.xlsx"
  var workbook = bookapi.newWorkbook("Src")
  let sheet = workbook.active
  sheet["A1"] = "ok"
  sheet["B1"] = 42.0
  sheet["B1"].style = style(bold = true)
  workbook.save(path)
  workbook.close()

  let loaded = openWorkbook(path)
  doAssert loaded.sheetCount == 1
  doAssert loaded[1].name == "Src"
  doAssert loaded["Src"]["A1"].value.asString == "ok"
  doAssert loaded["Src"]["B1"].value.asFloat == 42.0
  loaded.close()

  let opened = openWorkbook(path)
  doAssert opened[1].name == "Src"
  opened.close()

  let streaming = openReader(path)
  defer: streaming.close()
  doAssert streaming.count == 1
  doAssert streaming.sheet(0).name == "Src"
  doAssert streaming.sheet(0).index == 0
  doAssert streaming.sheet(0).visibility == svVisible
  doAssert not streaming.sheet(0).isHidden
  doAssert $svVeryHidden == "veryHidden"
  var streamedRows: seq[XlsxStreamRow] = @[]
  for row in streaming.sheet(0).rows:
    streamedRows.add row
  doAssert streamedRows.len == 1
  doAssert streamedRows[0].cell("A1").value == "ok"
  doAssert streamedRows[0].cell("B1").numberValue == 42.0

  let lazy = openReader(path, XlsxReaderOptions(sharedStrings: ssmLazy))
  defer: lazy.close()
  for row in lazy.sheet(0).rows:
    doAssert row.cell("A1").value == "ok"

  let serialCell = XlsxStreamCell(col: 0, reference: "A1", kind: sctDate,
                                value: "44197")
  let expected = dateTime(2021, mJan, 1, zone = utc())
  doAssert serialCell.dateTimeValue == expected
  doAssert serialCell.timeValue == expected.toTime
  let isoCell = XlsxStreamCell(col: 0, reference: "A1", kind: sctDate,
                             value: "2021-01-01T02:00:00+02:00")
  doAssert isoCell.dateTimeValue == expected
  var rejected = 0
  for value in ["not-a-date", "2021-01-01T02:00:00+99:00", "2958466"]:
    let badCell = XlsxStreamCell(col: 0, reference: "A1", kind: sctDate,
                               value: value)
    try:
      discard badCell.dateTimeValue
    except CatchableError:
      inc rejected
  doAssert rejected == 3

  let formulaCell = XlsxStreamCell(col: 0, reference: "A2", value: "7",
                                 formula: "A1+1", formulaType: sftShared,
                                 formulaRef: "A1:A2", sharedIndex: 0)
  doAssert formulaCell.hasFormula
  doAssert formulaCell.cachedValue == "7"
  doAssert $formulaCell.formulaType == "shared"
  doAssert $sftArray == "array"
  let plainCell = XlsxStreamCell(col: 0, reference: "A1", kind: sctNumber,
                               value: "1", sharedIndex: -1)
  doAssert not plainCell.hasFormula
  doAssert $plainCell.formulaType == ""
  doAssert plainCell.formulaRef == ""
  doAssert plainCell.sharedIndex == -1

  let emptyRange = XlsxCellRange()
  doAssert emptyRange.reference == ""
  doAssert emptyRange.firstRow == -1
  let cellRange = XlsxCellRange(reference: "B2:D4", firstRow: 1, firstCol: 1,
                              lastRow: 3, lastCol: 3)
  doAssert cellRange.lastCol == 3
  let columnRange = XlsxColumnRange(first: 0, last: 2, hidden: true,
                                  width: 9.5, outlineLevel: 1)
  doAssert columnRange.hidden
  doAssert columnRange.width == 9.5
  let definedName = XlsxDefinedName(name: "pi", value: "3.14", hidden: true)
  doAssert definedName.sheetIndex == -1
  doAssert definedName.hidden
  let streamedRow = XlsxStreamRow(index: 0, number: 1)
  doAssert not streamedRow.hidden
  doAssert streamedRow.outlineLevel == -1

main()
echo "tsrc: src entry point exports the public API"
