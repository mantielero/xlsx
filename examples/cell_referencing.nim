#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

# Example source: https://www.gemboxsoftware.com/spreadsheet/examples/c-sharp-excel-range/204

# Simplification: the v2 facade has no per-range border/outline styling
# (`sheet.range(...).outline = ...`), so only the range bounds are shown here.

import xlsx/book/bookapi
import std/strformat  # only for `&"..."`

var workbook = newWorkbook("Referencing")
let sheet = workbook.active

# Adjust the column width.
for i in 1..1024:
  sheet.col(i).width = 10.0

# Referencing cells from the sheet using cell names and (1-based) indexes.
sheet["A1"] = "Cell A1."
sheet[2, 1] = "Cell in 2nd row and 1st column [A2]."

# Referencing cells by row and column index.
sheet[4, 2] = "Cell in row 4 and column B [B4]."
sheet[5, 2] = "Cell in 5th row and 2nd column [B5]."

# Referencing cells by column letter/index together with a row number.
sheet[7, 3] = "Cell in column C and row 7 [C7]."
sheet[8, 3] = "Cell in 3rd column and 8th row [C8]."

# Referencing a cell range using A1 notation [G2:N12].
var span = sheet.range("G2:N12")
sheet["G2"] = &"Range {span.refText}: rows {span.firstRow}..{span.lastRow}, columns {span.firstCol}..{span.lastCol}"

# Referencing another cell range built from its bounds [I5:M11].
span = sheet.range("I5:M11")
sheet["I5"] = &"Range {span.refText}: rows {span.firstRow}..{span.lastRow}, columns {span.firstCol}..{span.lastCol}"

# Referencing a small cell range [K8:L9].
span = sheet.range("K8:L9")
sheet["K8"] = &"Range {span.refText}: rows {span.firstRow}..{span.lastRow}, columns {span.firstCol}..{span.lastCol}"

workbook.save("cell_referencing.xlsx")  # persisted example
workbook.close()
