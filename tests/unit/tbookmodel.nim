## Unit tests for the v2 editor model (PLAN-V2, phase 2): sparse cells, shared
## strings and the style table.

import std/[options, strutils, tables]
import ../../src/xlsx/core/styles
import ../../src/xlsx/book/model
import ../../src/xlsx/book/sst
import ../../src/xlsx/book/styletable

block: # sparse storage keeps only used cells and sorts columns
  let sheet = newSheetModel()
  doAssert sheet.isEmpty

  sheet.setCell(0, 0, XlsxCellValue(kind: xckNumber, number: 42, stringIndex: -1))
  sheet.setCell(0, 2, XlsxCellValue(kind: xckInlineString, text: "hi", stringIndex: -1))
  sheet.setCell(5, 1, XlsxCellValue(kind: xckBoolean, boolean: true, stringIndex: -1))

  doAssert not sheet.isEmpty
  doAssert sheet.usedRowCount == 2
  doAssert sheet.usedCellCount == 3

  # Row 0 cells are in ascending column order.
  var cols: seq[int]
  for item in sheet.rowData[0].cells:
    cols.add item.col
  doAssert cols == @[0, 2]

  doAssert sheet.cell(0, 0).number == 42
  doAssert sheet.cell(0, 2).text == "hi"
  doAssert sheet.cell(5, 1).boolean
  doAssert sheet.cell(1, 1).kind == xckEmpty

block: # overwrite, delete and empty-value removal
  let sheet = newSheetModel()
  sheet.setCell(2, 2, XlsxCellValue(kind: xckNumber, number: 1, stringIndex: -1))
  sheet.setCell(2, 2, XlsxCellValue(kind: xckNumber, number: 2, stringIndex: -1))
  doAssert sheet.cell(2, 2).number == 2
  sheet.setCell(2, 2, XlsxCellValue(kind: xckEmpty, stringIndex: -1))
  doAssert sheet.cell(2, 2).kind == xckEmpty
  doAssert sheet.isEmpty

block: # iterating rows and cells
  let sheet = newSheetModel()
  sheet.setCell(3, 0, XlsxCellValue(kind: xckNumber, number: 1, stringIndex: -1))
  sheet.setCell(1, 0, XlsxCellValue(kind: xckNumber, number: 2, stringIndex: -1))
  var rowOrder: seq[int]
  for row in sheet.rows:
    rowOrder.add row
  doAssert rowOrder == @[1, 3]

  var cells: seq[(int, int)]
  for row, col, value in sheet.allCells:
    cells.add (row, col)
  doAssert cells == @[(1, 0), (3, 0)]

block: # deleteRow and deleteColumn shift cells
  let sheet = newSheetModel()
  for row in 0 .. 2:
    sheet.setCell(row, 0, XlsxCellValue(kind: xckNumber, number: row.float,
                                      stringIndex: -1))
  sheet.deleteRow(1)
  doAssert sheet.usedRowCount == 2
  doAssert sheet.cell(0, 0).number == 0
  doAssert sheet.cell(1, 0).number == 2

  let sheet2 = newSheetModel()
  sheet2.setCell(0, 0, XlsxCellValue(kind: xckNumber, number: 1, stringIndex: -1))
  sheet2.setCell(0, 2, XlsxCellValue(kind: xckNumber, number: 3, stringIndex: -1))
  sheet2.deleteColumn(1)
  doAssert sheet2.cell(0, 1).number == 3
  doAssert sheet2.cell(0, 2).kind == xckEmpty

block: # column styles
  let sheet = newSheetModel()
  sheet.setColumnStyle(2, 5)
  doAssert sheet.columnStyle(2) == 5
  doAssert sheet.columnStyle(0) == 0
  sheet.setColumnStyle(2, 0)
  doAssert sheet.columnStyle(2) == 0

block: # shared strings intern, dedupe and preserve order
  let sst = newSharedStrings()
  doAssert sst.count == 0
  doAssert sst.intern("a") == 0
  doAssert sst.intern("b") == 1
  doAssert sst.intern("a") == 0   # deduplicated
  doAssert sst.count == 2
  doAssert sst.get(0) == "a"
  doAssert sst.get(1) == "b"

  sst.addExisting("a")
  sst.addExisting("c", rich = true)
  doAssert sst.count == 4
  doAssert sst.get(3) == "c"
  doAssert sst.isRich(3)

  doAssert sst.serializeBody().contains("<si><t>a</t></si>")
  doAssert sst.serializeBody().contains("xml:space=\"preserve\"") == false

block: # style table dedupes and starts after existing records
  let table = newStyleTable(existingCount = 4)
  doAssert table.existingCount == 4
  doAssert table.count == 4

  doAssert table.register(default(Style)) == 0
  let bold = table.register(fontStyle(boldFont()))
  doAssert bold >= 4
  doAssert table.register(fontStyle(boldFont())) == bold
  doAssert table.count == bold + 1

echo "tbookmodel: ok"
