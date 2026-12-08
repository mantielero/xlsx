#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

# Example source: https://xlsxwriter.readthedocs.io/example_hyperlink.html
#
# Simplification: the v2 facade does not yet expose hyperlink targets, so the
# URL is written as text and styled like a link.

import xlsx/book/bookapi
import xlsx/core/styles

var linkFont = Font()
linkFont.color = initColor("ff0000")
linkFont.hasBold = true
linkFont.bold = true
linkFont.underline = ulSingle
linkFont.size = 12.0
let redLink = cellStyle(Style(font: linkFont))

var workbook = newWorkbook("Hyperlink")
let sheet = workbook.active

sheet.col(1).width = 30

sheet["A1"] = "https://nim-lang.org/"
sheet["A1"].style = redLink

sheet["A3"] = "https://www.google.com/"
sheet["A3"].style = redLink

workbook.save("hyperlink.xlsx")  # write the workbook to disk
workbook.close()
