#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

# Example source: https://github.com/GemBoxLtd/GemBox.Spreadsheet.Examples/tree/master/C%23/Common%20Uses/Reading

import std/strutils
import xlsx/book/bookapi

# Print one cell value, padded and quoted unless numeric.
proc output(cell: Cell) =
  let value = cell.value
  var text = if value.isText: value.asString else: value.asString
  if text == "":
    text = "EMPTY"
  if text.len >= 9:
    text = text[0 ..< 9] & "..."
  if not value.isNumber:
    text = "\"" & text & "\""
  stdout.write(alignLeft(text, 15))

let workbook = openWorkbook("files/data.xlsx")

# Iterate every worksheet by name, then every non-empty cell row-major.
for i in 1 .. workbook.sheetCount:
  let sheet = workbook[i]
  echo "Worksheet: ", sheet.name
  for row in 1 .. 100:
    var wrote = false
    for col in 1 .. 20:
      let cell = sheet[row, col]
      if not cell.value.isEmpty:
        output(cell)
        wrote = true
    if wrote:
      stdout.write('\n')
  stdout.write('\n')

workbook.close()
