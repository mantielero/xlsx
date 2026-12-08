#====================================================================
#
#         xlsx - Open XML Spreadsheet (Excel) Library for Nim
#
#====================================================================

# Example source: https://xlsxwriter.readthedocs.io/example_doc_properties.html

import std/times
import xlsx/book/bookapi

var workbook = newWorkbook("Properties")

workbook.setProperties(DocProperties(
  title: "Document properties demo",
  subject: "Showing core and app properties",
  creator: "xlsx",
  keywords: "xlsx, spreadsheet, properties",
  description: "Written with the xlsx Nim library",
  lastModifiedBy: "xlsx",
  created: now(),
  hasCreated: true,
  modified: now(),
  hasModified: true,
  company: "https://nim-lang.org/"))

let sheet = workbook.active
sheet.col(1).width = 70
sheet["A1"] = "Open 'Workbook Properties' in Excel to inspect these values."

workbook.save("doc_properties.xlsx")  # write the workbook to disk
workbook.close()
