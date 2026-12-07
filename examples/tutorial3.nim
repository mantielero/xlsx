#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

# Example source: https://xlsxwriter.readthedocs.io/tutorial03.html

# Simplification: the legacy `collection()` object does not exist in the v2
# API, so the bold/money/date formats are applied directly to the cells they
# cover.

import xlsx/book/bookapi
import xlsx/core/styles
import std/times

# Some data we want to write to the worksheet.
const expenses = [
    ("Rent", "2013-01-13", 1000),
    ("Gas", "2013-01-14", 100),
    ("Food", "2013-01-16", 300),
    ("Gym", "2013-01-20", 50),
  ]

 # Create a workbook and add a worksheet.
var workbook = newWorkbook("Tutorial3")
let sheet = workbook.active

# Formats used by the cells below.
let bolds = style(bold = true)
let moneys = style(numFmt = "$#,##0")
let dates = style(numFmt = "mmmm d yyyy")

# Adjust the column width.
sheet.col(2).width = 15

# Write some data headers.
sheet["A1"] = "Item"
sheet["B1"] = "Date"
sheet["C1"] = "Cost"
sheet.range("A1:C1").style = bolds

# Start from the first cell below the headers (1-based row and column).
var (row, col) = (2, 1)

# Iterate over the data and write it out row by row.
for (item, date, cost) in expenses:
  sheet[row, col] = item
  sheet[row, col + 1] = parse(date, "yyyy-MM-dd")
  sheet[row, col + 2] = cost
  sheet[row, col + 1].style = dates
  sheet[row, col + 2].style = moneys
  inc row

# Write a total using a formula (without prefix "=").
sheet[row, 1] = "Total"
sheet[row, 3].formula = "SUM(C2:C5)"
sheet[row, 1].style = bolds
sheet[row, 3].style = moneys

workbook.save("tutorial3.xlsx")
workbook.close()
