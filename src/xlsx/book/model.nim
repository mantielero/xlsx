#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Sparse cell storage for one worksheet.
##
## A worksheet is a table of rows; each row holds its non-empty cells as
## `(column, cell)` pairs sorted by column. Cells are plain value objects (no
## per-cell `ref`), so a large sheet costs roughly one small record per used cell
## and nothing per empty cell. The model keeps the raw ingredients the editor
## needs to re-serialize a worksheet: cell kind, the value (number or
## shared-string index), the style index and optional formula metadata.

import std/[algorithm, tables]

type
  XlsxCellKind* = enum
    ## What a cell holds.
    xckEmpty
    xckNumber
    xckSharedString
      ## Text stored in `sharedStrings.xml`; `stringIndex` is set.
    xckInlineString
      ## Text stored inline; `text` is set.
    xckBoolean
    xckError
    xckDate
      ## A number displayed as a date; `number` is set.

  XlsxCellValue* = object
    ## One used cell.
    kind*: XlsxCellKind
    number*: float
      ## Numeric value for `xckNumber` / `xckDate`.
    stringIndex*: int
      ## Index into `sharedStrings.xml` for `xckSharedString`; -1 otherwise.
    text*: string
      ## Text for `xckInlineString` / `xckError`; empty otherwise.
    boolean*: bool
      ## Value for `xckBoolean`.
    style*: int
      ## `cellXfs` index, or 0 for the default.
    formula*: string
      ## Formula source without a leading `=`; empty when none.
    formulaArray*: bool
      ## The formula is a legacy CSE array formula.
    formulaRef*: string
      ## `ref` range of an array or shared formula; empty otherwise.
    dynamicArray*: bool
      ## The formula is a dynamic array (`cm="1"`).

  XlsxSheetCell* = object
    ## A cell together with its column.
    col*: int
    value*: XlsxCellValue

  XlsxRow* = object
    ## Non-empty cells of one row, sorted by column.
    cells*: seq[XlsxSheetCell]

  XlsxSheetModel* = ref object
    ## Sparse cell storage for a worksheet.
    rowData*: Table[int, XlsxRow]
      ## Row index to its used cells.
    columnStyles*: Table[int, int]
      ## Column index to its default `cellXfs` style (only non-zero entries).

proc newSheetModel*(): XlsxSheetModel =
  ## Create an empty worksheet model.
  XlsxSheetModel()

proc isEmpty*(sheet: XlsxSheetModel): bool {.inline.} =
  ## Whether the sheet has no used cells.
  sheet.rowData.len == 0

proc usedRowCount*(sheet: XlsxSheetModel): int {.inline.} =
  ## Number of rows with at least one used cell.
  sheet.rowData.len

proc usedCellCount*(sheet: XlsxSheetModel): int =
  ## Total number of used cells.
  for row in sheet.rowData.values:
    result += row.cells.len

proc findPosition(row: XlsxRow, col: int): int =
  ## Index of the first cell whose column is >= `col`.
  result = 0
  while result < row.cells.len and row.cells[result].col < col:
    inc result

proc setCell*(sheet: XlsxSheetModel, row, col: int, value: XlsxCellValue) =
  ## Store `value` at `(row, col)`, replacing any existing cell there.
  if row < 0 or col < 0:
    raise newException(ValueError, "negative cell coordinate")
  var r = sheet.rowData.getOrDefault(row)
  let position = r.findPosition(col)
  # A styled but empty cell must still be stored so its `s=` is serialized.
  let keep = value.kind != xckEmpty or value.style > 0
  if position < r.cells.len and r.cells[position].col == col:
    if not keep:
      r.cells.delete(position)
    else:
      r.cells[position].value = value
  elif keep:
    r.cells.insert(XlsxSheetCell(col: col, value: value), position)
  if r.cells.len == 0:
    sheet.rowData.del(row)
  else:
    sheet.rowData[row] = r

proc cell*(sheet: XlsxSheetModel, row, col: int): XlsxCellValue =
  ## Return the cell at `(row, col)`, or an empty value when unused.
  let r = sheet.rowData.getOrDefault(row)
  let position = r.findPosition(col)
  if position < r.cells.len and r.cells[position].col == col:
    r.cells[position].value
  else:
    XlsxCellValue(kind: xckEmpty, stringIndex: -1)

iterator rows*(sheet: XlsxSheetModel): int =
  ## Yield used row indices in ascending order.
  var indices: seq[int]
  for row in sheet.rowData.keys:
    indices.add row
  indices.sort()
  for row in indices:
    yield row

iterator allCells*(sheet: XlsxSheetModel): (int, int, XlsxCellValue) =
  ## Yield `(row, col, cell)` for every used cell in row-major order.
  var order: seq[int]
  for row in sheet.rowData.keys:
    order.add row
  order.sort()
  for row in order:
    for item in sheet.rowData[row].cells:
      yield (row, item.col, item.value)

proc setColumnStyle*(sheet: XlsxSheetModel, col: int, style: int) =
  ## Set the default style for a whole column.
  if style <= 0:
    sheet.columnStyles.del(col)
  else:
    sheet.columnStyles[col] = style

proc columnStyle*(sheet: XlsxSheetModel, col: int): int =
  ## Default style of a column, or 0.
  sheet.columnStyles.getOrDefault(col, 0)

proc deleteRow*(sheet: XlsxSheetModel, at: int, count = 1) =
  ## Remove `count` rows starting at `at` and shift lower rows up.
  if count < 1:
    raise newException(ValueError, "deleteRow count must be positive")
  var shifted = initTable[int, XlsxRow]()
  var indices: seq[int]
  for row in sheet.rowData.keys:
    indices.add row
  indices.sort()
  for row in indices:
    if row < at:
      shifted[row] = sheet.rowData[row]
    elif row >= at + count:
      shifted[row - count] = sheet.rowData[row]
  sheet.rowData = shifted

proc insertRow*(sheet: XlsxSheetModel, at: int, count = 1) =
  ## Insert `count` empty rows before `at`, shifting rows down.
  if count < 1:
    raise newException(ValueError, "insertRow count must be positive")
  var shifted = initTable[int, XlsxRow]()
  var indices: seq[int]
  for row in sheet.rowData.keys:
    indices.add row
  indices.sort()
  for row in indices:
    if row < at:
      shifted[row] = sheet.rowData[row]
    else:
      shifted[row + count] = sheet.rowData[row]
  sheet.rowData = shifted

proc deleteColumn*(sheet: XlsxSheetModel, at: int, count = 1) =
  ## Remove `count` columns starting at `at` and shift higher columns left.
  if count < 1:
    raise newException(ValueError, "deleteColumn count must be positive")
  var updated = initTable[int, XlsxRow]()
  for row, r in sheet.rowData:
    var cells: seq[XlsxSheetCell]
    for item in r.cells:
      if item.col < at:
        cells.add item
      elif item.col >= at + count:
        cells.add XlsxSheetCell(col: item.col - count, value: item.value)
    if cells.len > 0:
      updated[row] = XlsxRow(cells: cells)
  sheet.rowData = updated

  var styles = initTable[int, int]()
  for col, style in sheet.columnStyles:
    if col < at:
      styles[col] = style
    elif col >= at + count:
      styles[col - count] = style
  sheet.columnStyles = styles

proc insertColumn*(sheet: XlsxSheetModel, at: int, count = 1) =
  ## Insert `count` empty columns before `at`, shifting columns right.
  if count < 1:
    raise newException(ValueError, "insertColumn count must be positive")
  var updated = initTable[int, XlsxRow]()
  for row, r in sheet.rowData:
    var cells: seq[XlsxSheetCell]
    for item in r.cells:
      if item.col < at:
        cells.add item
      else:
        cells.add XlsxSheetCell(col: item.col + count, value: item.value)
    if cells.len > 0:
      updated[row] = XlsxRow(cells: cells)
  sheet.rowData = updated

  var styles = initTable[int, int]()
  for col, style in sheet.columnStyles:
    if col < at:
      styles[col] = style
    else:
      styles[col + count] = style
  sheet.columnStyles = styles
