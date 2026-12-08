## Unit tests for Phase 5.1a style-sheet and theme access.

import std/[os, sequtils, strutils]
import ../../src/xlsx/styles
import ../../src/xlsx/zipio

const
  Sample = "tests/fixtures/openpyxl/sample.xlsx"
  Conditional = "tests/fixtures/openpyxl/conditional_formatting.xlsx"
  ClosedXml = "tests/fixtures/closedxml/inlined_richtext.xlsx"

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string): string =
  getTempDir() / "xl-styles-" & name & ".xlsx"

proc expectStylesError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxStylesError"
  except XlsxStylesError:
    discard

proc rawFragment(xml, tag: string): string =
  let openTag = "<" & tag
  let first = xml.find(openTag)
  doAssert first >= 0, "missing <" & tag & ">"
  let contentStart = xml.find('>', first)
  let closing = xml.find("</" & tag & ">", contentStart)
  doAssert closing >= 0, "missing </" & tag & ">"
  result = xml[first .. closing + tag.len + 2]

proc rawBytes(archive: XlsxZipArchive, name: string): string =
  let raw = archive.rawEntryData(name)
  result = newString(raw.len)
  if raw.len > 0:
    copyMem(result[0].addr, raw.data, raw.len)

proc assertSameArchive(source, saved: string) =
  let original = openZip(source)
  let updated = openZip(saved)
  try:
    doAssert original.count == updated.count
    for entry in original.entries:
      if entry.kind == zkDirectory:
        continue
      let other = updated.entry(entry.name)
      doAssert other.crc32 == entry.crc32, "CRC changed: " & entry.name
      doAssert original.rawBytes(entry.name) == updated.rawBytes(entry.name),
        "clean entry changed: " & entry.name
  finally:
    original.close()
    updated.close()

proc testFixtureReads(root: string) =
  let document = openStylesDocument(root / Sample)
  defer: closeStyles(document)
  doAssert document.cellXfCount == 17
  doAssert document.cellStyleXfCount >= 1
  doAssert document.numFmtCount == 5
  doAssert document.fontCount == 8
  doAssert document.fillCount == 5
  doAssert document.borderCount == 2
  doAssert document.xfs().len == 17
  doAssert document.xfs(named = true).len >= 1
  doAssert document.namedStyles[0].name == "Normal"
  doAssert document.namedStyles[0].xfId == 0
  doAssert document.dxfCount == 0
  doAssert document.themeColors.len >= 12
  doAssert document.indexedColors.len == 0

  let conditional = openStylesDocument(root / Conditional)
  defer: closeStyles(conditional)
  doAssert conditional.dxfCount == 164
  doAssert conditional.dxfs().len == 164
  doAssert conditional.namedStyles.len == 13

  let closedXml = openStylesDocument(root / ClosedXml)
  defer: closeStyles(closedXml)
  doAssert closedXml.indexedColors.len > 0
  doAssert closedXml.indexedColors[0].rgb.len == 8

proc testNoOpPreservesBytes(root: string) =
  let source = root / Sample
  let target = tempPath("noop")
  copyFile(source, target)
  let document = openStylesDocument(target)
  document.saveStyles()
  closeStyles(document)
  assertSameArchive(source, target)
  removeFile(target)

proc testStylesEdits(root: string) =
  let source = root / Sample
  let target = tempPath("edit")
  copyFile(source, target)
  var document = openStylesDocument(target)
  document.addNamedStyle("Custom Total", 1, builtinId = -1)
  document.addDxf("<dxf><font><b val=\"1\"/></font></dxf>")
  document.setIndexedColors(@["FF112233", "445566"])
  document.setThemeColors(@[("accent1", "AABBCC")])
  document.saveStyles()
  closeStyles(document)

  let result = openStylesDocument(target)
  defer:
    closeStyles(result)
    removeFile(target)
  doAssert result.cellXfCount == 17
  doAssert result.namedStyles.anyIt(it.name == "Custom Total")
  doAssert result.namedStyles.anyIt(it.name == "Normal")
  doAssert result.dxfCount == 1
  doAssert result.dxfs()[0].contains("<b val=\"1\"/>")
  doAssert result.indexedColors.len == 2
  doAssert result.indexedColors[0].rgb == "FF112233"
  doAssert result.indexedColors[1].rgb == "FF445566"
  for color in result.themeColors:
    if color.name == "accent1":
      doAssert color.rgb == "AABBCC"
  doAssert result.themeColors.len >= 12

  let original = openZip(source)
  let updated = openZip(target)
  try:
    let before = original.readEntry("xl/styles.xml")
    let after = updated.readEntry("xl/styles.xml")
    doAssert after.contains("<dxf><font><b val=\"1\"/></font></dxf>")
    doAssert after.find("<?xml version", 1) < 0
    doAssert updated.readEntry("xl/theme/theme1.xml").contains(
      "<a:accent1><a:srgbClr val=\"AABBCC\"/></a:accent1>")
    for tag in ["numFmts", "fonts", "fills", "borders", "cellXfs"]:
      doAssert rawFragment(before, tag) == rawFragment(after, tag),
        "raw subtree changed: " & tag
    for entry in original.entries:
      if entry.kind == zkDirectory or
         entry.name in ["xl/styles.xml", "xl/theme/theme1.xml"]:
        continue
      doAssert original.readEntry(entry.name) == updated.readEntry(entry.name),
        "unrelated part changed: " & entry.name
  finally:
    original.close()
    updated.close()

proc testValidation(root: string) =
  let target = tempPath("invalid")
  copyFile(root / Sample, target)
  var document = openStylesDocument(target)
  expectStylesError(proc() = document.addDxf("<notDxf/>"))
  expectStylesError(proc() = document.setIndexedColors(@["not-a-color"]))
  expectStylesError(proc() = document.setThemeColors(@[("accent1", "xyz")]))
  closeStyles(document)
  removeFile(target)

when isMainModule:
  let root = repoRoot()
  testFixtureReads(root)
  testNoOpPreservesBytes(root)
  testStylesEdits(root)
  testValidation(root)
  echo "tests/unit/tstyles.nim: OK"
