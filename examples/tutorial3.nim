#====================================================================
#
#         xlsx - Open XML Spreadsheet (Excel) Library for Nim
#
#====================================================================

# Example source: https://xlsxwriter.readthedocs.io/tutorial03.html
#
# The v2 API has no `collection()` helper, so the bold, currency and date
# formats are applied directly to the cells they cover.

import std/times
import xlsx/book/bookapi
import xlsx/core/styles

# Each row: a label, the ISO date it was spent, and the amount.
let expenses = [
  ("Rent", "2013-01-13", 1000), ("Gas", "2013-01-14", 100),
  ("Food", "2013-01-16", 300), ("Gym", "2013-01-20", 50)
  ]  # end of sample rows

var workbook = newWorkbook("Tutorial3")
let sheet = workbook.active

let boldStyle = style(bold = true)
let moneyStyle = style(numFmt = "$#,##0")
let dateStyle = style(numFmt = "mmmm d yyyy")

# Widen the date column.
sheet.col(2).width = 15

sheet["A1"] = "Item"
sheet["B1"] = "Date"
sheet["C1"] = "Cost"
sheet.range("A1:C1").style = boldStyle

var r = 2
for (label, isoDate, cost) in expenses:
  sheet[r, 1] = label
  sheet[r, 2] = parse(isoDate, "yyyy-MM-dd")
  sheet[r, 3] = cost
  sheet[r, 2].style = dateStyle
  sheet[r, 3].style = moneyStyle
  r += 1

sheet[r, 1] = "Total"
sheet[r, 3].formula = "SUM(C2:C5)"
sheet[r, 1].style = boldStyle
sheet[r, 3].style = moneyStyle

workbook.save("tutorial3.xlsx")  # persisted example
workbook.close()
