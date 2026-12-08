## Unit tests for dirty tracking and lossless saves.

import std/[os, strutils]
import ../../src/xlsx/opc

proc rawBytes(archive: XlsxZipArchive, name: string): string =
  let raw = archive.rawEntryData(name)
  result = newString(raw.len)
  if raw.len > 0:
    copyMem(result[0].addr, raw.data, raw.len)

proc tempCopy(source, target: string) =
  copyFile(source, target)

proc assertSameRawParts(source, saved: string) =
  let original = openZip(source)
  let result = openZip(saved)
  doAssert original.count == result.count
  for entry in original.entries:
    doAssert result.hasEntry(entry.name), "missing " & entry.name
    if entry.kind == zkDirectory:
      continue
    doAssert original.rawBytes(entry.name) == result.rawBytes(entry.name),
      "compressed bytes differ for " & entry.name
  original.close()
  result.close()

proc testUnchangedSave() =
  let source = "examples/files/data.xlsx"
  let target = getTempDir() / "xl-dirty-unchanged.xlsx"
  let pkg = openPackage(source)
  doAssert not pkg.isDirty("xl/workbook.xml")
  pkg.save(target)
  assertSameRawParts(source, target)
  pkg.close()
  removeFile(target)

proc testDirtyPart() =
  let source = "examples/files/data.xlsx"
  let working = getTempDir() / "xl-dirty-working.xlsx"
  let target = getTempDir() / "xl-dirty-saved.xlsx"
  tempCopy(source, working)

  let pkg = openPackage(working)
  let original = pkg.readPart("xl/workbook.xml")
  let replacement = original.replace("<workbook ", "<workbook edited=\"yes\" ")
  doAssert replacement != original
  pkg.markDirty("xl/workbook.xml", replacement)
  doAssert pkg.isDirty("xl/workbook.xml")
  doAssert not pkg.isDirty("xl/styles.xml")
  pkg.save(target)

  # The package is reloaded from the saved file.
  doAssert pkg.readPart("xl/workbook.xml") == replacement
  doAssert not pkg.isDirty("xl/workbook.xml")

  let saved = openZip(target)
  doAssert saved.readEntry("xl/workbook.xml") == replacement
  doAssert saved.readEntry("xl/styles.xml") == pkg.readPart("xl/styles.xml")
  saved.close()

  let originalZip = openZip(source)
  let savedZip = openZip(target)
  for entry in originalZip.entries:
    if entry.kind != zkFile or entry.name == "xl/workbook.xml":
      continue
    doAssert originalZip.rawBytes(entry.name) == savedZip.rawBytes(entry.name),
      "unexpected recompression of " & entry.name
  originalZip.close()
  savedZip.close()
  pkg.close()
  removeFile(working)
  removeFile(target)

proc testInPlaceSave() =
  let source = "examples/files/data.xlsx"
  let working = getTempDir() / "xl-dirty-inplace.xlsx"
  tempCopy(source, working)
  let pkg = openPackage(working)
  let replacement = pkg.readPart("docProps/app.xml") & "<!-- saved -->"
  pkg.markDirty("docProps/app.xml", replacement)
  pkg.save(working)
  doAssert pkg.readPart("docProps/app.xml") == replacement
  pkg.close()
  let archive = openZip(working)
  doAssert archive.readEntry("docProps/app.xml") == replacement
  archive.close()
  removeFile(working)

proc testCorpus() =
  var files = 0
  for path in walkDirRec("tests/fixtures", yieldFilter = {pcFile}):
    if path.endsWith(".xlsx") or path.endsWith(".xltx"):
      inc files
      let target = getTempDir() / "xl-dirty-corpus.xlsx"
      let pkg = openPackage(path)
      pkg.save(target)
      assertSameRawParts(path, target)
      pkg.close()
      removeFile(target)
  doAssert files > 10

testUnchangedSave()
testDirtyPart()
testInPlaceSave()
testCorpus()
echo "tdirty: all dirty tracking tests passed"
