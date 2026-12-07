#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

# Example source: https://xlsxwriter.readthedocs.io/example_doc_properties.html

import std/times
import xlsx/book/bookapi

var workbook = newWorkbook("Properties")

workbook.setProperties(DocProperties(
  title: "This is an example spreadsheet",
  subject: "With document properties",
  creator: "xlsx",
  keywords: "Sample, Example, Properties",
  description: "Created with Nim xlsx",
  lastModifiedBy: "xlsx",
  created: now(),
  hasCreated: true,
  modified: now(),
  hasModified: true,
  company: "https://nim-lang.org/"
))

let sheet = workbook.active
sheet.col(1).width = 70
sheet["A1"] = "Select 'Workbook Properties' to see properties."

workbook.save("doc_properties.xlsx")
workbook.close()
