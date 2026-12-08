#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

# Example source: https://xlsxwriter.readthedocs.io/example_merge_rich.html
#
# Simplification: the v2 facade writes plain cell text, so this shows a merged,
# centred cell rather than per-run rich text.

import xlsx/book/bookapi
import xlsx/core/styles

var workbook = newWorkbook("Merge Rich String")
let sheet = workbook.active

sheet.range("B2:E5").merge()  # one merged cell
sheet["B2"] = "This is red and this is blue"
var align = Alignment()
align.hasHorizontal = true
align.horizontal = haCenter
align.hasVertical = true
align.vertical = vcCenter
sheet["B2"].style = cellStyle(Style(alignment: align))

workbook.save("merge_rich_string.xlsx")  # persisted example
workbook.close()
