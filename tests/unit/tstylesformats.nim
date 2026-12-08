## Unit tests for Phase 5.1b typed style formats.

import std/[options, os, strutils]
import ../../src/xlsx/styles
import ../../src/xlsx/zipio

const
  Sample = "tests/fixtures/openpyxl/sample.xlsx"
  Conditional = "tests/fixtures/openpyxl/conditional_formatting.xlsx"

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string): string =
  getTempDir() / "xl-styles-formats-" & name & ".xlsx"

proc expectStylesError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxStylesError"
  except XlsxStylesError:
    discard

proc rawFragment(xml, tag: string): string =
  let first = xml.find("<" & tag)
  doAssert first >= 0, "missing <" & tag & ">"
  let contentStart = xml.find('>', first)
  let closing = xml.find("</" & tag & ">", contentStart)
  if closing >= 0:
    result = xml[first .. closing + tag.len + 2]
  else:
    let endTag = xml.find('>', contentStart)
    doAssert endTag >= 0, "unterminated <" & tag & ">"
    result = xml[first .. endTag]

proc assertOtherPartsUnchanged(source, saved: string) =
  let original = openZip(source)
  let updated = openZip(saved)
  try:
    for entry in original.entries:
      if entry.kind == zkDirectory or entry.name == "xl/styles.xml":
        continue
      doAssert original.readEntry(entry.name) == updated.readEntry(entry.name),
        "unexpected change: " & entry.name
  finally:
    original.close()
    updated.close()

proc testTypedReads(root: string) =
  let document = openStylesDocument(root / Sample)
  defer: closeStyles(document)
  doAssert document.numFmts.len == 5
  doAssert document.numFmts[0].id == 5
  doAssert document.numFmts[0].code.contains("$")
  doAssert document.fonts.len == 8
  doAssert document.fonts[0].name == "Calibri"
  doAssert document.fonts[1].hasBold and document.fonts[1].bold
  doAssert document.fonts[1].size == 12.0
  doAssert document.fills.len == 5
  doAssert document.borders.len == 2
  doAssert document.cellStyle(0).font.size == 11.0
  doAssert document.cellStyle(2).alignment.horizontal == haCenter
  doAssert document.cellStyle(2).alignment.vertical == vcCenter
  expectStylesError(proc() = discard document.cellStyle(-1))
  expectStylesError(proc() = discard document.cellStyle(1000))

  for index, xf in document.xfs():
    if xf.numFmtId >= 164:
      var expected = -1
      for fmtIndex, item in document.numFmts:
        if item.id == xf.numFmtId:
          expected = fmtIndex
          break
      doAssert expected >= 0
      doAssert document.cellStyle(index).numFmt.code ==
        document.numFmts[expected].code

  let conditional = openStylesDocument(root / Conditional)
  defer: closeStyles(conditional)
  let dxfs = conditional.dxfStyles()
  doAssert dxfs.len == 164
  doAssert dxfs[0].font.color.rgb == "FF9C0006"
  doAssert dxfs[0].fill.pattern.bgColor.rgb == "FFFFC7CE"
  doAssert dxfs[1].font.hasBold and not dxfs[1].font.bold
  doAssert dxfs[1].font.underline == ulDouble
  doAssert dxfs[1].border.top.style == bsThin
  doAssert dxfs[2].border.left.style == bsDashDot

proc testDxfTypedRoundTrip(root: string) =
  let source = root / Conditional
  let target = tempPath("dxf-roundtrip")
  copyFile(source, target)
  var document = openStylesDocument(target)
  let before = document.dxfStyles()
  for index, style in before:
    document.updateDxfStyle(index, style)
  document.saveStyles()
  closeStyles(document)

  let result = openStylesDocument(target)
  defer:
    closeStyles(result)
    removeFile(target)
  doAssert result.dxfStyles() == before
  assertOtherPartsUnchanged(source, target)

proc testStableIds(root: string) =
  let source = root / Sample
  let target = tempPath("ids")
  copyFile(source, target)
  var document = openStylesDocument(target)

  doAssert document.internNumFmt("0.00") == 2
  let customId = document.internNumFmt("0.000")
  doAssert customId >= 164
  doAssert document.internNumFmt("0.000") == customId

  var arial = Font()
  arial.name = "Arial"
  arial.size = 11.0
  doAssert document.internFont(document.fonts()[1]) == 1
  let arialId = document.internFont(arial)
  doAssert document.internFont(arial) == arialId
  doAssert document.internBorder(document.borders()[0]) == 0

  let solid = Fill(kind: fkPattern, pattern: Pattern(
    kind: pkSolid, fgColor: initColor("FF123456")))
  doAssert document.internFill(solid) == document.internFill(solid)

  var centerAl = Alignment()
  centerAl.hasHorizontal = true
  centerAl.horizontal = haCenter
  let style = Style(font: arial, fill: solid, alignment: centerAl)
  let oldXfCount = document.cellXfCount
  let newXf = document.addCellXf(style)
  doAssert newXf == oldXfCount
  doAssert document.cellStyle(newXf).font.name == "Arial"
  doAssert document.cellStyle(newXf).alignment.horizontal == haCenter
  document.updateCellXf(1, style)
  doAssert document.cellXfCount == oldXfCount + 1
  document.clearCellXf(2)
  doAssert document.cellXfCount == oldXfCount + 1
  expectStylesError(proc() = document.clearCellXf(-1))

  let dxfStyle = Style(font: Font(hasBold: true, bold: false))
  let oldDxfCount = document.dxfCount
  let newDxf = document.addDxfStyle(dxfStyle)
  let secondDxf = document.addDxfStyle(fontStyle(boldFont()))
  doAssert newDxf == oldDxfCount
  doAssert document.dxfStyles()[newDxf].font.hasBold and not document.dxfStyles()[newDxf].font.bold
  document.updateDxfStyle(0, dxfStyle)
  doAssert document.dxfCount == oldDxfCount + 2
  document.clearDxf(1)
  doAssert document.dxfCount == oldDxfCount + 2
  document.saveStyles()
  closeStyles(document)

  let result = openStylesDocument(target)
  defer:
    closeStyles(result)
    removeFile(target)
  doAssert result.cellXfCount == oldXfCount + 1
  doAssert result.cellStyle(newXf).font.name == "Arial"
  doAssert result.cellStyle(1).font.name == "Arial"
  doAssert result.cellStyle(2).font == result.fonts()[0]
  doAssert result.cellStyle(2).fill == result.fills()[0]
  doAssert result.cellStyle(2).border == result.borders()[0]
  doAssert result.cellStyle(2).alignment == default(Alignment)
  doAssert result.cellStyle(2).numFmt.code == "General"
  doAssert result.dxfCount == oldDxfCount + 2
  doAssert result.dxfStyles()[newDxf].font.hasBold and not result.dxfStyles()[newDxf].font.bold
  doAssert result.dxfStyles()[0].font.hasBold and not result.dxfStyles()[0].font.bold
  doAssert result.dxfStyles()[secondDxf] == default(Style)

  let original = openZip(source)
  let updated = openZip(target)
  try:
    let before = original.readEntry("xl/styles.xml")
    let after = updated.readEntry("xl/styles.xml")
    for tag in ["cellStyles", "tableStyles", "extLst"]:
      doAssert rawFragment(before, tag) == rawFragment(after, tag),
        "raw subtree changed: " & tag
  finally:
    original.close()
    updated.close()
  assertOtherPartsUnchanged(source, target)

when isMainModule:
  let root = repoRoot()
  testTypedReads(root)
  testDxfTypedRoundTrip(root)
  testStableIds(root)
  echo "tests/unit/tstylesformats.nim: OK"
