#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

# Example source: https://xlsxwriter.readthedocs.io/tutorial01.html

# Simplification: the legacy `collection()` object does not exist in the v2
# API, so the bold/money formats are applied directly to the cells they cover.

import xlsx/book/bookapi
import xlsx/core/styles

# Some data we want to write to the worksheet.
const expenses = {
  "Rent": 1000,
  "Gas": 100,
  "Food": 300,
  "Gym": 50,
}

# Create a workbook and add a worksheet.
var workbook = newWorkbook("Tutorial2")
let sheet = workbook.active

# Formats used by the cells below.
let bold = style(bold = true)
let money = style(numFmt = "$#,##0")

# Write some data headers. `[]` is syntactic sugar of a cell in a sheet.
sheet["A1"] = "Item"
sheet["B1"] = "Cost"
sheet.range("A1:B1").style = bold

# Start from the first cell below the headers.
var row = 2

# Iterate over the data and write it out row by row.
for (item, cost) in expenses:
  sheet[row, 1] = item
  sheet[row, 2] = cost
  sheet[row, 2].style = money
  inc row

# Write a total using a formula (without prefix "=").
sheet[row, 1] = "Total"
sheet[row, 2].formula = "SUM(B2:B5)"
sheet[row, 1].style = bold
sheet[row, 2].style = money

workbook.save("tutorial2.xlsx")
workbook.close()
