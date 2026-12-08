## Unit tests for the v2 facade, phase 4 block 5a: data validation.

import std/[os, strutils]
import ../../src/xlsx/core/value
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/zipio

proc sheetXml(path: string): string =
  let z = openZip(path)
  try: z.readEntry("xl/worksheets/sheet1.xml")
  finally: z.close()

block: # list validation from literal values
  let path = getTempDir() / "xl-val-list.xlsx"
  var wb = newWorkbook()
  wb.active["A1"] = "pick"
  wb.active.addValidation listValidation("B1:B10", ["Red", "Green", "Blue"])
  wb.save(path)
  wb.close()
  let xml = sheetXml(path)
  doAssert "<dataValidations count=\"1\">" in xml
  doAssert "type=\"list\"" in xml
  doAssert "showErrorMessage=\"1\"" in xml
  doAssert "<formula1>\"Red,Green,Blue\"</formula1>" in xml
  doAssert "sqref=\"B1:B10\"" in xml
  removeFile(path)

block: # list validation from a range strips the leading '='
  let path = getTempDir() / "xl-val-range.xlsx"
  var wb = newWorkbook()
  wb.active.addValidation listValidationRange("D1", "=$A$1:$A$3")
  wb.save(path)
  wb.close()
  doAssert "<formula1>$A$1:$A$3</formula1>" in sheetXml(path)
  removeFile(path)

block: # numeric between validation with two formulas
  let path = getTempDir() / "xl-val-num.xlsx"
  var wb = newWorkbook()
  wb.active.addValidation numberValidation("C1:C10", xvoBetween, "1", "100")
  wb.save(path)
  wb.close()
  let xml = sheetXml(path)
  doAssert "type=\"decimal\"" in xml
  doAssert "operator=\"between\"" in xml
  doAssert "<formula1>1</formula1><formula2>100</formula2>" in xml
  removeFile(path)

block: # custom rule carries messages and error style
  let path = getTempDir() / "xl-val-custom.xlsx"
  var wb = newWorkbook()
  var v = XlsxValidation(sqref: "E1", kind: xvtCustom, formula1: "ISNUMBER(E1)")
  v.errorStyle = xvesWarning
  v.errorTitle = "Bad"
  v.error = "Enter a number"
  v.showErrorMessage = true
  wb.active.addValidation v
  wb.save(path)
  wb.close()
  let xml = sheetXml(path)
  doAssert "type=\"custom\"" in xml
  doAssert "errorStyle=\"warning\"" in xml
  doAssert "errorTitle=\"Bad\"" in xml
  doAssert "error=\"Enter a number\"" in xml
  doAssert "<formula1>ISNUMBER(E1)</formula1>" in xml
  removeFile(path)

block: # future functions are qualified in validation formulas
  let path = getTempDir() / "xl-val-xlfn.xlsx"
  var wb = newWorkbook()
  var v = XlsxValidation(sqref: "A1", kind: xvtCustom)
  v.formula1 = "ISNUMBER(XMATCH(A1,B:B))"
  wb.active.addValidation v
  wb.save(path)
  wb.close()
  doAssert "_xlfn.XMATCH(A1,B:B)" in sheetXml(path)
  removeFile(path)

echo "tbookvalidation: ok"
