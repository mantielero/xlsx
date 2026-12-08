#====================================================================
#
#         xlsx - Open XML Spreadsheet (Excel) Library for Nim
#
#====================================================================

# Example source: https://xlsxwriter.readthedocs.io/tutorial01.html
#
# The v2 API has no `collection()` helper, so the bold and currency formats are
# applied directly to the cells they cover.

import xlsx/book/bookapi
import xlsx/core/styles

# A label and its cost for each row.
let monthlyCosts = [
  ("Rent", 1000),
  ("Gas", 100),
  ("Food", 300),
  ("Gym", 50),
]

var workbook = newWorkbook("Tutorial2")
let sheet = workbook.active

let boldStyle = style(bold = true)
let moneyStyle = style(numFmt = "$#,##0")

sheet["A1"] = "Item"
sheet["B1"] = "Cost"
sheet.range("A1:B1").style = boldStyle

var r = 2
for (label, cost) in monthlyCosts:
  sheet[r, 1] = label
  sheet[r, 2] = cost
  sheet[r, 2].style = moneyStyle
  r += 1

sheet[r, 1] = "Total"
sheet[r, 2].formula = "SUM(B2:B5)"
sheet[r, 1].style = boldStyle
sheet[r, 2].style = moneyStyle

workbook.save("tutorial2.xlsx")  # persisted example
workbook.close()
