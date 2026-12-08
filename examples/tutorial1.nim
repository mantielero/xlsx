#====================================================================
#
#         xlsx - Open XML Spreadsheet (Excel) Library for Nim
#
#====================================================================

# Example source: https://xlsxwriter.readthedocs.io/tutorial01.html

import xlsx/book/bookapi

# The rows to write: a label and its cost.
let monthlyCosts = [
  ("Rent", 1000),
  ("Gas", 100),
  ("Food", 300),
  ("Gym", 50),
]

var workbook = newWorkbook("Tutorial1")
let sheet = workbook.active

# Write the header for the total row after the data.
var r = 1
for (label, cost) in monthlyCosts:
  sheet[r, 1] = label
  sheet[r, 2] = cost
  r += 1

# Totals: a text label and a formula over the cost column.
sheet[r, 1] = "Total"
sheet[r, 2].formula = "SUM(B1:B4)"

workbook.save("tutorial1.xlsx")  # persisted example
workbook.close()
