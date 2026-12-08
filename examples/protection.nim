#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

# Example source: https://xlsxwriter.readthedocs.io/example_protection.html

import xlsx/book/bookapi
import xlsx/core/styles

var workbook = newWorkbook("Sheet1")
let sheet = workbook.active

# Format the columns to make the text more visible.
sheet.col(1).width = 40

# Write a locked, unlocked and hidden cell.
sheet["A1"] = "Cell B1 is locked. It cannot be edited."
sheet["A2"] = "Cell B2 is unlocked. It can be edited."
sheet["A3"] = "Cell B3 is hidden. The formula isn't visible."

sheet.range("B1:B3").formula = "1+2"  # same formula in the range

# Per-cell protection: locked by default, unlocked and hidden variants.
var unlocked = Protection()
unlocked.hasLocked = true
unlocked.locked = false
sheet["B2"].style = cellStyle(Style(protection: unlocked))
var hidden = Protection()
hidden.hasHidden = true
hidden.hidden = true
sheet["B3"].style = cellStyle(Style(protection: hidden))

# Turn worksheet protection on.
sheet.protectSheet()

workbook.save("protection.xlsx")  # write the workbook to disk
workbook.close()
