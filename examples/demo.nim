#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

# Simplification: the v2 style builder only covers font weight/slant/size,
# text and fill colors and number formats. Borders, alignment and font names
# are not part of it, and the legacy `collection()` groups do not exist, so
# those parts of the original demo are reduced to the formats v2 can express.

import xlsx/book/bookapi
import xlsx/core/styles
import std/[strformat, times]

const DateFmt = style(numFmt = "yyyy/m/d")

proc writeDemo() =
  # Create a workbook and use its first sheet.
  var workbook = newWorkbook("Demo")
  let sheet = workbook.active

  # Write data to a cell.
  sheet["A1"] = "Letter"
  sheet["B1"] = "Number"
  sheet["C1"] = "Formula"
  sheet["D1"] = "Date"

  # Write columns of values from arrays of `Value`.
  sheet.range("A2:A4").put([textValue("A"), textValue("B"), textValue("C")])
  sheet.range("B2:B4").put([numberValue(1), numberValue(2), numberValue(3)])

  # Write dates: a `DateTime` becomes a date-formatted serial automatically.
  for i in 0..2:
    sheet["D" & $(i + 2)] = now() + initDuration(days = i)

  # Write more dates with an explicit number format.
  for i in 5..10:
    sheet[i, 4] = now() + initDuration(days = (i - 1))
    sheet[i, 4].style = DateFmt

  # Write a formula to a cell. The cached value is written first and the
  # formula second, so the cell keeps both (Excel recalculates on open).
  sheet["C2"] = 0
  sheet["C2"].formula = "POWER(B2, 2)"  # square of B2

  # Write formulas to the cells of a range, one formula per cell.
  for i in 3..10:
    sheet[i, 3] = 0
    sheet[i, 3].formula = &"POWER(B{i}, 2)"

  # Add more data via a range iterator.
  for cell in sheet.range("A5:A11"):
    cell[] = $chr(cell.row - 1 + 'A'.ord)

  # Add more data via a column handle (rows 5..11).
  for colIndex in 4..10:
    sheet[colIndex + 1, 2] = colIndex

  # Set the width of a column.
  sheet.col("D").width = 15.0

  # Set the font of the header row.
  sheet.range("A1:D1").style = style(bold = true)

  # save the file
  workbook.save("demo.xlsx")  # write the file
  workbook.close()

proc readDemo() =
  # Open the workbook and get the active worksheet.
  let workbook = openWorkbook("demo.xlsx")
  let sheet = workbook.active

  assert sheet["A1"].value.asString == "Letter"
  assert sheet["C2"].formula == "POWER(B2, 2)"

  # Count the used cells and find the used range by scanning.
  var used = 0
  var lastRow = 0
  var lastCol = 0
  for r in 1..11:
    for c in 1..4:
      if not sheet[r, c].value.isEmpty:
        inc used
        lastRow = max(lastRow, r)
        lastCol = max(lastCol, c)

  assert used == 42
  assert (lastRow, lastCol) == (11, 4)

  # Iterate over the cells of a range. Row first by default.
  var values: seq[string] = @[]
  for cell in sheet.range("A2:B4"):
    values.add cell.value.asString
  doAssert values == @["A", "1", "B", "2", "C", "3"]

  # Iterate over the same range column first.
  values.setLen(0)
  for col in 1..2:
    for row in 2..4:
      values.add sheet[row, col].value.asString
  doAssert values == @["A", "B", "C", "1", "2", "3"]

  # Read dates back: the cells carry a date number format, so they are
  # returned as date values rather than as bare serials.
  let d2 = sheet["D2"].value
  let d3 = sheet["D3"].value
  assert d2.isDate and d3.isDate
  assert d2.asDateTime.get < d3.asDateTime.get

  # Read a formula back.
  assert sheet["C3"].formula == "POWER(B3, 2)"

  workbook.close()

when isMainModule:  # entry point
  # Write the demo workbook, then read it back to prove the round trip.
  writeDemo()
  readDemo()
