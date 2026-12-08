#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

# Example source: https://www.gemboxsoftware.com/spreadsheet/examples/c-sharp-vb-net-excel-library/601

import xlsx/book/bookapi

var workbook = newWorkbook("Hello World")
let sheet = workbook.active

# Cells are addressed by A1 reference or 1-based `(row, col)`.
sheet["A1"] = "English:"
sheet[1, 2] = "Hello"

sheet["A2"] = "Russian:"
sheet[2, 2] = "Здравствуйте"

sheet["A3"] = "Chinese:"
sheet["B3"] = "你好"

sheet["A4"] = "Japanese:"
sheet["B4"] = "こんにちは"

sheet["A6"] = "In order to see Russian, Chinese, and Japanese characters " &
  "you need to have appropriate fonts on your PC."
sheet.range("A6:J6").merge()

workbook.save("hello_world.xlsx")  # write the workbook to disk
workbook.close()
