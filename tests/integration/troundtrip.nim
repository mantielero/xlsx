## Lossless round-trip tests for Phase 1, task 1.6.
##
## Every fixture is opened and saved without changes: all ZIP entries must keep
## their names and their raw compressed bytes. Then one metadata part is marked
## dirty in every fixture and only that part may change. Finally a real cell
## value is edited in one worksheet and only that worksheet may change.

import std/[json, os, strutils]
import ../../src/xlsx/opc

proc rawBytes(archive: XlsxZipArchive, name: string): string =
  let raw = archive.rawEntryData(name)
  result = newString(raw.len)
  if raw.len > 0:
    copyMem(result[0].addr, raw.data, raw.len)

proc entryNames(archive: XlsxZipArchive): seq[string] =
  for entry in archive.entries:
    result.add entry.name

proc assertSameArchive(source, saved: string, dirtyName = "") =
  let original = openZip(source)
  let updated = openZip(saved)
  try:
    doAssert original.count == updated.count,
      "entry count changed: " & source
    doAssert original.entryNames == updated.entryNames,
      "entry names changed: " & source
    for entry in original.entries:
      let savedEntry = updated.entry(entry.name)
      doAssert savedEntry.kind == entry.kind,
        "entry kind changed: " & entry.name
      if entry.kind == zkDirectory or entry.name == dirtyName:
        continue
      doAssert savedEntry.compression == entry.compression,
        "compression method changed: " & entry.name
      doAssert savedEntry.crc32 == entry.crc32,
        "CRC changed: " & entry.name
      doAssert original.rawBytes(entry.name) == updated.rawBytes(entry.name),
        "compressed bytes changed for clean entry: " & entry.name
      doAssert original.readEntry(entry.name) == updated.readEntry(entry.name),
        "part bytes changed for clean entry: " & entry.name
  finally:
    original.close()
    updated.close()

proc insertXmlComment(xml: string): string =
  ## Insert a comment just before the last closing tag, preserving the rest.
  let close = xml.rfind("</")
  if close < 0:
    raise newException(ValueError, "XML part has no closing tag")
  result = xml[0 ..< close] & "<!-- xl-roundtrip dirty -->" & xml[close .. ^1]

proc firstWorksheetPart(pkg: XlsxOpcPackage): string =
  for relationship in pkg.relationships("xl/workbook.xml"):
    if relationship.kind.endsWith("/worksheet"):
      doAssert pkg.hasPart(relationship.target),
        "worksheet relationship points to a missing part: " & relationship.target
      return relationship.target
  raise newException(ValueError, "workbook has no worksheet relationship")

proc editFirstCellValue(xml: string): string =
  ## Change the first cached cell value to a known number.
  let open = xml.find("<v>")
  if open < 0:
    raise newException(ValueError, "worksheet has no cached cell value")
  let valueStart = open + 3
  let rest = xml[valueStart .. ^1]
  let relativeClose = rest.find("</v>")
  if relativeClose <= 0:
    raise newException(ValueError, "worksheet has no closing cached value")
  let valueEnd = valueStart + relativeClose
  let replacement = if rest[0 ..< relativeClose] == "7": "8" else: "7"
  result = xml[0 ..< valueStart] & replacement & xml[valueEnd .. ^1]

proc unchangedRoundTrip(source, target: string) =
  let pkg = openPackage(source)
  pkg.save(target)
  pkg.close()
  assertSameArchive(source, target)
  removeFile(target)

proc dirtyPartRoundTrip(source, target, part: string) =
  let pkg = openPackage(source)
  doAssert pkg.hasPart(part), "missing dirty-test part: " & part
  let original = pkg.readPart(part)
  let replacement = insertXmlComment(original)
  doAssert replacement != original
  pkg.markDirty(part, replacement)
  doAssert pkg.isDirty(part)
  pkg.save(target)
  doAssert not pkg.isDirty(part)
  doAssert pkg.readPart(part) == replacement
  pkg.close()

  assertSameArchive(source, target, part)
  let saved = openZip(target)
  doAssert saved.readEntry(part) == replacement
  saved.close()
  removeFile(target)

proc cellChangeRoundTrip(source, target: string) =
  let pkg = openPackage(source)
  let sheetPart = firstWorksheetPart(pkg)
  let original = pkg.readPart(sheetPart)
  let replacement = editFirstCellValue(original)
  doAssert replacement != original
  pkg.markDirty(sheetPart, replacement)
  pkg.save(target)
  pkg.close()

  assertSameArchive(source, target, sheetPart)
  let saved = openZip(target)
  doAssert saved.readEntry(sheetPart) == replacement
  saved.close()
  removeFile(target)
  echo "troundtrip: edited one cell in ", sheetPart

proc inPlaceRoundTrip(source, target: string) =
  copyFile(source, target)
  let pkg = openPackage(target)
  pkg.save(target)
  pkg.close()
  assertSameArchive(source, target)
  removeFile(target)

proc run(root: string) =
  let reference = parseFile(root / "tests" / "fixtures" / "reference.json")
  doAssert reference["schemaVersion"].getInt == 1
  var
    index = 0
    fixtures = 0

  for fixture in reference["fixtures"]:
    let source = root / fixture["path"].getStr
    doAssert fileExists(source), "missing fixture: " & source
    inc fixtures
    inc index

    let unchangedTarget = getTempDir() /
      ("xl-roundtrip-unchanged-" & $index & ".xlsx")
    unchangedRoundTrip(source, unchangedTarget)

    let dirtyTarget = getTempDir() /
      ("xl-roundtrip-dirty-" & $index & ".xlsx")
    dirtyPartRoundTrip(source, dirtyTarget, "xl/workbook.xml")

  doAssert fixtures == reference["fixtures"].len

  let dateFixture = root / "tests" / "fixtures" / "calamine" / "date.xlsx"
  cellChangeRoundTrip(dateFixture,
    getTempDir() / "xl-roundtrip-cell.xlsx")
  inPlaceRoundTrip(dateFixture,
    getTempDir() / "xl-roundtrip-inplace.xlsx")

  echo "troundtrip: ", fixtures,
    " fixtures kept all clean entries byte-identical after unchanged and dirty saves"

when isMainModule:
  var root = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(root)
  run(root)
