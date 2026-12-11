#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Ergonomic streaming facade over the constant-memory writer and reader.
##
## `streamWriter` writes rows with `append(values...)` (1-based, auto row
## number); `streamRows` iterates a worksheet yielding `Value`s. Both reuse the
## existing `writer/stream` and `reader/stream` engines; this module only maps
## them to the v2 `Value` type and the ergonomic call shapes.


import ../core/value
import ../reader/stream as readerStream
import ../writer/stream as writerStream

export value

type
  StreamWriter* = ref object
    ## A constant-memory workbook writer.
    writer: writerStream.XlsxStreamingWriter
    row: int
      ## Number of rows written so far.

  StreamSheet* = ref object
    ## A worksheet being streamed (only `append` is available).
    owner: StreamWriter

  StreamRow* = object
    ## One row yielded by `streamRows`.
    cells: seq[Value]
      ## Values by 1-based column (index 0 is column 1).

proc toWriteCell(value: Value): writerStream.XlsxWriteCell =
  case value.kind
  of xvkEmpty:
    writerStream.XlsxWriteCell(kind: writerStream.wckEmpty)
  of xvkNumber, xvkDate:
    writerStream.numberCell(value.number)
  of xvkText:
    writerStream.textCell(value.text)
  of xvkBoolean:
    writerStream.boolCell(value.boolean)
  of xvkError:
    writerStream.XlsxWriteCell(kind: writerStream.wckError, text: value.text)

proc streamWriter*(path: string, sheetName = "Sheet1"): StreamWriter =
  ## Create a new workbook and start writing its first worksheet.
  StreamWriter(writer: writerStream.openStreamingWriter(path, sheetName), row: 0)

proc addSheet*(w: StreamWriter, name: string): StreamSheet =
  ## The streaming writer supports one worksheet; returns a handle for `append`.
  ## `name` is accepted for API symmetry (the sheet is the workbook's sheet).
  StreamSheet(owner: w)

proc append*(s: StreamSheet, values: varargs[Value]) =
  ## Append the next row to the streamed worksheet.
  inc s.owner.row
  var cells: seq[writerStream.XlsxWriteCell]
  for value in values:
    cells.add toWriteCell(value)
  s.owner.writer.writeRow(s.owner.row, cells)

proc close*(w: StreamWriter) =
  ## Finish the worksheet and close the archive.
  if w != nil and w.writer != nil:
    writerStream.close(w.writer)
    w.writer = nil

# ----------------------------------------------------------------------------
# Reading
# ----------------------------------------------------------------------------

iterator streamRows*(path: string, sheet = ""): StreamRow =
  ## Iterate a worksheet, yielding each row's values (1-based).
  var reader = readerStream.openReader(path)
  try:
    let target =
      if sheet.len > 0: reader.sheet(sheet)
      else: reader.sheet(0)
    for row in target.rows:
      var values: seq[Value]
      var maxCol = -1
      for cell in row.cells:
        maxCol = max(maxCol, cell.col)
      values.setLen(maxCol + 1)
      for cell in row.cells:
        values[cell.col] =
          case cell.kind
          of readerStream.sctNumber, readerStream.sctDate:
            Value(kind: (if cell.kind == readerStream.sctDate: xvkDate
                         else: xvkNumber), number: cell.numberValue)
          of readerStream.sctBoolean:
            boolValue(cell.boolValue)
          of readerStream.sctError:
            errorValue(cell.value)
          else:
            textValue(cell.value)
      yield StreamRow(cells: values)
  finally:
    reader.close()

proc cellValue*(row: StreamRow, col: int): Value =
  ## The value at 1-based `col` in a streamed row.
  if col >= 1 and col <= row.cells.len: row.cells[col - 1]
  else: emptyValue()
