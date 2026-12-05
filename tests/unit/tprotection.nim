## Unit tests for sheet and workbook protection.

import std/[options, os, strutils]
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/core/sheetprotection
import ../../src/xlsx/core/workbookprotection
import ../../src/xlsx/reader
import ../../src/xlsx/writer
import ../../src/xlsx/protection

block: # sheet protection legacy password round-trip
  let dir = getTempDir() / "xl-protection-test"
  createDir(dir)
  let path = dir / "sheet.xlsx"
  var wb = newWorkbook("Sheet1")
  wb.active.protectSheet(SheetProtection(
    enabled: true, objects: true, scenarios: true, password: "ABCD",
    allowed: defaultAllowed()))
  wb.save(path)
  wb.close()

  var reader = openReader(path)
  let p = reader.sheet(0).protection.get
  doAssert p.enabled
  doAssert p.objects
  doAssert p.scenarios
  doAssert p.password == "ABCD"
  reader.close()
  removeDir(dir)

block: # sheet protection modern hash attrs round-trip
  let dir = getTempDir() / "xl-protection-test2"
  createDir(dir)
  let path = dir / "sheet-modern.xlsx"
  var wb = newWorkbook("Sheet1")
  wb.active.protectSheet(SheetProtection(
    enabled: true, allowed: defaultAllowed(), algorithmName: "SHA-512",
    hashValue: "hash", saltValue: "salt", spinCount: 100000))
  wb.save(path)
  wb.close()

  var reader = openReader(path)
  let p = reader.sheet(0).protection.get
  doAssert p.enabled
  doAssert p.algorithmName == "SHA-512"
  doAssert p.hashValue == "hash"
  doAssert p.saltValue == "salt"
  doAssert p.spinCount == 100000
  reader.close()
  removeDir(dir)

block: # workbook protection round-trip
  let dir = getTempDir() / "xl-protection-test3"
  createDir(dir)
  let path = dir / "wb.xlsx"
  var wb = newWorkbook("Sheet1")
  wb.protectWorkbook(WorkbookProtection(
    lockStructure: true, lockWindows: false,
    algorithmName: "SHA-512", hashValue: "h", saltValue: "s",
    spinCount: 100000))
  wb.save(path)
  wb.close()

  var reader = openReader(path)
  doAssert reader.workbookProtection.lockStructure
  doAssert not reader.workbookProtection.lockWindows
  doAssert reader.workbookProtection.algorithmName == "SHA-512"
  doAssert reader.workbookProtection.hashValue == "h"
  doAssert reader.workbookProtection.saltValue == "s"
  doAssert reader.workbookProtection.spinCount == 100000
  reader.close()
  removeDir(dir)

block: # stream writer/reader sheet protection round-trip
  let dir = getTempDir() / "xl-protection-test4"
  createDir(dir)
  let path = dir / "stream-sheet.xlsx"
  var writer = openStreamingWriter(path)
  writer.setSheetProtection(SheetProtection(
    enabled: true,
    allowed: defaultAllowed() + {paFormatCells},
    algorithmName: "SHA-512", hashValue: "hash", saltValue: "salt",
    spinCount: 100000))
  writer.writeRow(1, @[textCell("ok")])
  writer.close()

  var reader = openReader(path)
  try:
    let sheet = reader.sheet(0)
    doAssert sheet.protection.isSome
    let p = sheet.protection.get
    doAssert p.enabled
    doAssert paFormatCells in p.allowed
    doAssert p.algorithmName == "SHA-512"
    doAssert p.hashValue == "hash"
    doAssert p.saltValue == "salt"
    doAssert p.spinCount == 100000
  finally:
    reader.close()
  removeDir(dir)

block: # stream writer/reader workbook protection round-trip
  let dir = getTempDir() / "xl-protection-test5"
  createDir(dir)
  let path = dir / "stream-wb.xlsx"
  var writer = openStreamingWriter(path)
  writer.setWorkbookProtection(WorkbookProtection(
    lockStructure: true, lockWindows: false,
    algorithmName: "SHA-512", hashValue: "h", saltValue: "s",
    spinCount: 100000))
  writer.writeRow(1, @[textCell("ok")])
  writer.close()

  var reader = openReader(path)
  try:
    let p = reader.workbookProtection
    doAssert p.lockStructure
    doAssert not p.lockWindows
    doAssert p.algorithmName == "SHA-512"
    doAssert p.hashValue == "h"
    doAssert p.saltValue == "s"
    doAssert p.spinCount == 100000
  finally:
    reader.close()
  removeDir(dir)

block: # stream reader reads v2-written protection
  let dir = getTempDir() / "xl-protection-test6"
  createDir(dir)
  let path = dir / "v2.xlsx"
  var wb = newWorkbook("Sheet1")
  wb.active.protectSheet(SheetProtection(enabled: true, password: "ABCD",
                                         allowed: defaultAllowed()))
  wb.protectWorkbook(WorkbookProtection(lockStructure: true))
  wb.save(path)
  wb.close()

  var reader = openReader(path)
  try:
    doAssert reader.sheet(0).protection.isSome
    doAssert reader.sheet(0).protection.get.enabled
    doAssert reader.sheet(0).protection.get.password == "ABCD"
    doAssert reader.workbookProtection.lockStructure
  finally:
    reader.close()
  removeDir(dir)

block: # default semantics: editing actions locked, selection allowed
  let defaults = defaultAllowed()
  doAssert paSelectLockedCells in defaults
  doAssert paSelectUnlockedCells in defaults
  doAssert paFormatCells notin defaults
  doAssert paInsertRows notin defaults
  # A sheet protected with only defaults omits the editing attributes.
  let xml = sheetProtectionXml(SheetProtection(enabled: true,
                                               allowed: defaults))
  doAssert "formatCells" notin xml
  doAssert "selectLockedCells" notin xml   # allowed by default → omitted
  # Explicitly allowing an edit writes =\"0\"; locking selection writes =\"1\".
  var p = SheetProtection(enabled: true, allowed: defaults)
  p.allowed.excl paSelectLockedCells
  p.allowed.incl paFormatCells
  let xml2 = sheetProtectionXml(p)
  doAssert "formatCells=\"0\"" in xml2
  doAssert "selectLockedCells=\"1\"" in xml2
  # Round-trip: parse the serialized element back.
  doAssert not p.isAllowed(paSelectLockedCells)
  doAssert p.isAllowed(paFormatCells)
  # An unprotected sheet allows everything.
  doAssert (SheetProtection()).isAllowed(paFormatCells)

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
