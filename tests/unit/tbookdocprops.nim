## Unit tests for the v2 facade, phase 4 block 6: doc properties + protection.

import std/[os, strutils]
import ../../src/xlsx/core/value
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/protection
import ../../src/xlsx/zipio

proc partXml(path, name: string): string =
  let z = openZip(path)
  try: z.readEntry(name)
  finally: z.close()

block: # core, app and custom document properties
  let path = getTempDir() / "xl-props.xlsx"
  var wb = newWorkbook()
  wb.active["A1"] = 1
  wb.setTitle("Quarterly Report")
  wb.setCreator("Alice")
  wb.addCustomProperty("Department", "Finance")
  wb.addCustomProperty("Reviewed", "true", xdpBoolean)
  wb.save(path)
  wb.close()
  doAssert "<dc:title>Quarterly Report</dc:title>" in partXml(path, "docProps/core.xml")
  doAssert "<dc:creator>Alice</dc:creator>" in partXml(path, "docProps/core.xml")
  doAssert "<Application>xl</Application>" in partXml(path, "docProps/app.xml")
  let custom = partXml(path, "docProps/custom.xml")
  doAssert "name=\"Department\"><vt:lpwstr>Finance</vt:lpwstr>" in custom
  doAssert "name=\"Reviewed\"><vt:bool>true</vt:bool>" in custom
  removeFile(path)

block: # setProperties applies several fields at once
  let path = getTempDir() / "xl-props-set.xlsx"
  var wb = newWorkbook()
  wb.active["A1"] = 1
  wb.setProperties(XlDocProperties(title: "T", subject: "S", company: "ACME"))
  wb.save(path)
  wb.close()
  doAssert "<dc:title>T</dc:title>" in partXml(path, "docProps/core.xml")
  doAssert "<dc:subject>S</dc:subject>" in partXml(path, "docProps/core.xml")
  doAssert "<Company>ACME</Company>" in partXml(path, "docProps/app.xml")
  removeFile(path)

block: # sheet protection stores a verifiable legacy hash
  let path = getTempDir() / "xl-prot-sheet.xlsx"
  var wb = newWorkbook()
  wb.active["A1"] = 1
  wb.active.protectSheet("secret", allowSorting = true)
  wb.save(path)
  wb.close()
  let sheet = partXml(path, "xl/worksheets/sheet1.xml")
  doAssert "<sheetProtection sheet=\"1\"" in sheet
  doAssert "sort=\"0\"" in sheet
  let hash = legacyPasswordHash("secret")
  doAssert ("password=\"" & hash & "\"") in sheet
  doAssert verifyLegacyPassword("secret", hash)
  removeFile(path)

block: # workbook protection locks the structure
  let path = getTempDir() / "xl-prot-wb.xlsx"
  var wb = newWorkbook()
  wb.active["A1"] = 1
  wb.protectWorkbook("boss")
  wb.save(path)
  wb.close()
  let wx = partXml(path, "xl/workbook.xml")
  doAssert "<workbookProtection lockStructure=\"1\"" in wx
  doAssert ("workbookPassword=\"" & legacyPasswordHash("boss") & "\"") in wx
  removeFile(path)

block: # unprotect removes sheet protection
  let path = getTempDir() / "xl-prot-off.xlsx"
  var wb = newWorkbook()
  wb.active["A1"] = 1
  wb.active.protectSheet("x")
  wb.active.unprotectSheet()
  wb.save(path)
  wb.close()
  doAssert "<sheetProtection" notin partXml(path, "xl/worksheets/sheet1.xml")
  removeFile(path)

echo "tbookdocprops: ok"
