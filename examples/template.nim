#====================================================================
#
#         xlsx - Open XML Spreadsheet (Excel) Library for Nim
#
#====================================================================

# Template source: https://templates.office.com/en-us/invoice-with-sales-tax-tm03986960

import xlsx/book/bookapi
import std/random

randomize(1234)  # deterministic sample data

# Open the invoice template and work on its first sheet.
var invoice = openWorkbook("files/template.xltx")
let sheet = invoice.active

# Blank out the sample line items.
for cell in sheet.range("B11:D20"):
  cell[] = ""

# Fill a random number of line items below the "Item" label in B10.
let itemCount = rand(5 .. 9)
for n in 1 .. itemCount:
  sheet[10 + n, 2] = "Item #" & $n
  sheet[10 + n, 4] = rand(50 .. 300)

# Wire up the totals.
sheet["D21"].formula = "SUM(D11:D20)"   # subtotal
sheet["D23"].formula = "D21*D22"       # tax
sheet["D25"].formula = "D21+D23+D24"   # grand total

invoice.save("invoice.xlsx")
invoice.close()
