## Executable golden contract for the v2 editor API.
##
## Mirrors the baseline examples and the date test through a v2 save/open round
## trip, asserting the behaviours the golden snapshots (`basic.txt`,
## `edit.txt`) pin. Replaces the frozen v1 API contract for 2.0.0.

import std/[options, os, times]
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/core/styles

proc assertEditorContract() =
  let path = getTempDir() / "xl-golden-contract.xlsx"
  var workbook = newWorkbook("Api")
  let sheet = workbook.active

  # hello_world.nim: A1 and index writing.
  sheet["A1"] = "English:"
  sheet[1, 2] = "Hello"
  sheet["A2"] = "Russian:"
  sheet["A3"] = "Chinese:"
  sheet["A4"] = "Japanese:"
  sheet["B4"] = "こんにちは"
  sheet["A6"] = "merged"
  sheet.range("A6:J6").merge()

  # cell_referencing.nim: index and A1 references.
  sheet["B4"] = "B4"
  sheet[5, 2] = "B5"
  sheet["C7"] = "C7"
  sheet[8, 3] = "C8"
  doAssert sheet.range("G2:N12").refText == "G2:N12"

  # Formulas.
  sheet["D1"].formula = "SUM(A1:A2)"

  # Styles: bold header and a date number format.
  sheet["E1"] = "Nim Homepage"
  sheet["E1"].style = style(bold = true)
  sheet["G1"] = 40000.0
  sheet["G1"].style = style(numFmt = "yyyy-mm-dd")

  # Protection and properties.
  sheet.protectSheet()
  workbook.setProperties(DocProperties(
    title: "Golden contract", subject: "v2 API", creator: "xl",
    keywords: "golden,contract", application: "Microsoft Excel"))

  workbook.save(path)
  workbook.close()

  let loaded = openWorkbook(path)
  doAssert loaded.sheetCount == 1
  let ls = loaded["Api"]

  doAssert ls["A1"].value.asString == "English:"
  doAssert ls["B1"].value.asString == "Hello"
  doAssert ls["A2"].value.asString == "Russian:"
  doAssert ls["A3"].value.asString == "Chinese:"
  doAssert ls["A4"].value.asString == "Japanese:"
  doAssert ls["A6"].value.asString == "merged"
  doAssert ls["B4"].value.asString == "B4"
  doAssert ls[5, 2].value.asString == "B5"
  doAssert ls["C7"].value.asString == "C7"
  doAssert ls[8, 3].value.asString == "C8"

  doAssert ls.merges == @["A6:J6"]

  doAssert ls["D1"].formula == "SUM(A1:A2)"
  doAssert ls["G1"].value.asFloat == 40000.0

  loaded.close()
  removeFile(path)

proc assertReadingExample() =
  let workbook = openWorkbook("examples/files/data.xlsx")
  doAssert workbook.sheetCount == 1
  doAssert workbook[1].name == "Sheet1"
  doAssert workbook["Sheet1"]["A2"].value.asString == "Man-made object"
  doAssert workbook["Sheet1"]["B2"].value.asString == "Nationality"
  doAssert workbook["Sheet1"]["B3"].value.asString == "USSR"
  workbook.close()

proc assertDateConversion() =
  let workbook = openWorkbook("tests/dates/dates.xlsx")
  let sheet = workbook.active
  doAssert sheet["A1"].value.asDateTime.get ==
    dateTime(2022, mFeb, 12, 0, 0, 0, 0, utc())
  doAssert sheet["A2"].value.asDateTime.get ==
    dateTime(1945, mDec, 25, 0, 0, 0, 0, utc())
  doAssert sheet["A3"].value.asDateTime.get ==
    dateTime(1995, mApr, 1, 0, 0, 0, 0, utc())
  doAssert sheet["A4"].value.asDateTime.get ==
    dateTime(1900, mJan, 11, 0, 0, 0, 0, utc())
  doAssert sheet["A5"].value.asDateTime.get ==
    dateTime(1900, mMar, 3, 0, 0, 0, 0, utc())
  doAssert sheet["A7"].value.asDateTime.get ==
    dateTime(1900, mMar, 3, 13, 0, 0, 0, utc())
  workbook.close()

assertEditorContract()
assertReadingExample()
assertDateConversion()
echo "tgolden: all contract checks passed"
