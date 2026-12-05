## Unit tests for sheet and workbook protection.

import std/[os, options]
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/reader
import ../../src/xlsx/writer
import ../../src/xlsx/protection

block: # sheet protection legacy password round-trip
  let dir = getTempDir() / "xl-protection-test"
  createDir(dir)
  let path = dir / "sheet.xlsx"
  var wb = newWorkbook("Sheet1")
  wb.active.protectSheet(XlSheetProtectionSpec(
    sheet: true, objects: true, scenarios: true, password: "ABCD"))
  wb.save(path)
  wb.close()

  var reader = openReader(path)
  let p = reader.sheet(0).protection.get
  doAssert p.sheet == some(true)
  doAssert p.objects == some(true)
  doAssert p.scenarios == some(true)
  doAssert p.password == some("ABCD")
  reader.close()
  removeDir(dir)

block: # sheet protection modern hash attrs round-trip
  let dir = getTempDir() / "xl-protection-test2"
  createDir(dir)
  let path = dir / "sheet-modern.xlsx"
  var wb = newWorkbook("Sheet1")
  wb.active.protectSheet(XlSheetProtectionSpec(
    sheet: true, algorithmName: "SHA-512", hashValue: "hash",
    saltValue: "salt", spinCount: 100000))
  wb.save(path)
  wb.close()

  var reader = openReader(path)
  let p = reader.sheet(0).protection.get
  doAssert p.sheet == some(true)
  doAssert p.algorithmName == some("SHA-512")
  doAssert p.hashValue == some("hash")
  doAssert p.saltValue == some("salt")
  doAssert p.spinCount == some(100000)
  reader.close()
  removeDir(dir)

block: # workbook protection round-trip
  let dir = getTempDir() / "xl-protection-test3"
  createDir(dir)
  let path = dir / "wb.xlsx"
  var wb = newWorkbook("Sheet1")
  wb.protectWorkbook(XlWorkbookProtectionSpec(
    lockStructure: true, lockWindows: false,
    algorithmName: "SHA-512", hashValue: "h", saltValue: "s",
    spinCount: 100000))
  wb.save(path)
  wb.close()

  var reader = openReader(path)
  doAssert reader.workbookProtection.lockStructure == some(true)
  doAssert reader.workbookProtection.lockWindows == some(false)
  doAssert reader.workbookProtection.workbookAlgorithmName == some("SHA-512")
  doAssert reader.workbookProtection.workbookHashValue == some("h")
  doAssert reader.workbookProtection.workbookSaltValue == some("s")
  doAssert reader.workbookProtection.workbookSpinCount == some(100000)
  reader.close()
  removeDir(dir)

block: # stream writer/reader sheet protection round-trip
  let dir = getTempDir() / "xl-protection-test4"
  createDir(dir)
  let path = dir / "stream-sheet.xlsx"
  var writer = openStreamingWriter(path)
  writer.setSheetProtection(XlStreamSheetProtection(
    sheet: some(true),
    formatCells: some(false),
    algorithmName: some("SHA-512"),
    hashValue: some("hash"),
    saltValue: some("salt"),
    spinCount: some(100000)
  ))
  writer.writeRow(1, @[textCell("ok")])
  writer.close()

  var reader = openReader(path)
  try:
    let sheet = reader.sheet(0)
    doAssert sheet.protection.isSome
    let p = sheet.protection.get
    doAssert p.sheet == some(true)
    doAssert p.formatCells == some(false)
    doAssert p.algorithmName == some("SHA-512")
    doAssert p.hashValue == some("hash")
    doAssert p.saltValue == some("salt")
    doAssert p.spinCount == some(100000)
  finally:
    reader.close()
  removeDir(dir)

block: # stream writer/reader workbook protection round-trip
  let dir = getTempDir() / "xl-protection-test5"
  createDir(dir)
  let path = dir / "stream-wb.xlsx"
  var writer = openStreamingWriter(path)
  writer.setWorkbookProtection(XlStreamWorkbookProtection(
    lockStructure: some(true),
    lockWindows: some(false),
    workbookAlgorithmName: some("SHA-512"),
    workbookHashValue: some("h"),
    workbookSaltValue: some("s"),
    workbookSpinCount: some(100000)
  ))
  writer.writeRow(1, @[textCell("ok")])
  writer.close()

  var reader = openReader(path)
  try:
    let p = reader.workbookProtection
    doAssert p.lockStructure == some(true)
    doAssert p.lockWindows == some(false)
    doAssert p.workbookAlgorithmName == some("SHA-512")
    doAssert p.workbookHashValue == some("h")
    doAssert p.workbookSaltValue == some("s")
    doAssert p.workbookSpinCount == some(100000)
  finally:
    reader.close()
  removeDir(dir)

block: # stream reader reads v2-written protection
  let dir = getTempDir() / "xl-protection-test6"
  createDir(dir)
  let path = dir / "v2.xlsx"
  var wb = newWorkbook("Sheet1")
  wb.active.protectSheet(XlSheetProtectionSpec(sheet: true, password: "ABCD"))
  wb.protectWorkbook(XlWorkbookProtectionSpec(lockStructure: true))
  wb.save(path)
  wb.close()

  var reader = openReader(path)
  try:
    doAssert reader.sheet(0).protection.isSome
    doAssert reader.sheet(0).protection.get.sheet == some(true)
    doAssert reader.sheet(0).protection.get.password == some("ABCD")
    doAssert reader.workbookProtection.lockStructure == some(true)
  finally:
    reader.close()
  removeDir(dir)

block: # legacy XOR hash helpers
  doAssert legacyPasswordHash("password") == "83AF"
  doAssert legacyPasswordHash("test") == "CBEB"
  doAssert verifyLegacyPassword("password", "83AF")
  doAssert verifyLegacyPassword("password", "83af")
  doAssert not verifyLegacyPassword("wrong", "83AF")

block: # modern SHA-512 hash helpers
  let salt = @[byte 1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16]
  let h = makeProtectionHash("password", "SHA-512", 100000, salt)
  doAssert h.algorithmName == "SHA-512"
  doAssert h.saltValue == "AQIDBAUGBwgJCgsMDQ4PEA=="
  doAssert h.hashValue == "TSYBrGYZxjPTCOzImDtkt2YGb7Hjy5C10nY1raoGleFhTztptzJAbqP9zp2L6O78zgzzEWfGqmBI6QRZk8PHkA=="
  doAssert h.spinCount == 100000
  doAssert verifyProtectionHash("password", h)
  doAssert not verifyProtectionHash("wrong", h)

echo "tprotection: ok"
