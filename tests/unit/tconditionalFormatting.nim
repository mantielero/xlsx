## Unit tests for Phase 5.3b–5.3c typed conditional formatting.
##
## The streaming reader exposes core and compatibility `<cfRule>` records with
## typed cfvo and color data. The writer emits schema-ordered
## `<conditionalFormatting>` blocks and can copy opaque `<extLst>` fragments
## verbatim, including x14 rules.

import std/[os, strutils, tables]
import ../../src/xlsx
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/xmlio/spandom
import ../../src/xlsx/zipio
import ../../tools/xmlcmp

const
  FormattingFixture = "tests/fixtures/openpyxl/conditional_formatting.xlsx"

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string): string =
  getTempDir() / "xl-conditional-" & name & ".xlsx"

proc partText(path, part: string): string =
  let zip = openZip(path)
  defer: zip.close()
  zip.readEntry(part)

proc sheetDoc(path: string): XlsxXmlSpanDom =
  parseSpandom(partText(path, "xl/worksheets/sheet1.xml"))

proc formattingFragments(path: string): seq[string] =
  let doc = sheetDoc(path)
  for child in doc.root.children:
    if child.localName == "conditionalFormatting":
      result.add doc.serializeNode(child)

proc fragmentBySqref(path, sqref: string): string =
  for fragment in formattingFragments(path):
    if fragment.find("sqref=\"" & sqref & "\"") >= 0:
      return fragment
  doAssert false, "missing conditional formatting fragment for " & sqref

proc extensionFragment(path: string): string =
  let ext = sheetDoc(path).root.findChild("extLst")
  doAssert ext != nil
  sheetDoc(path).serializeNode(ext)

proc ruleExtensionFragment(path, sqref: string): string =
  let doc = sheetDoc(path)
  for child in doc.root.children:
    if child.localName == "conditionalFormatting" and
       child.attrValue("sqref") == sqref:
      let rule = child.findChild("cfRule")
      doAssert rule != nil
      let ext = rule.findChild("extLst")
      doAssert ext != nil
      return doc.serializeNode(ext)
  doAssert false, "missing rule extension for " & sqref

proc findFormat(sheet: XlsxStreamSheet, sqref: string): XlsxConditionalFormatting =
  for format in sheet.conditionalFormatting:
    if format.sqref == sqref:
      return format
  doAssert false, "missing streamed conditional formatting for " & sqref

proc expectWriteError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxWriteError"
  except XlsxWriteError:
    discard

proc testFixtureRead(root: string) =
  let reader = openReader(root / FormattingFixture)
  try:
    let sheet = reader.sheet(0)
    doAssert sheet.conditionalFormatting.len == 30
    doAssert sheet.hasExtensions
    var counts = {xcfColorScale: 0, xcfDataBar: 0, xcfIconSet: 0,
                  xcfCellIs: 0, xcfExpression: 0, xcfTop10: 0,
                  xcfAboveAverage: 0, xcfDuplicateValues: 0,
                  xcfUniqueValues: 0, xcfContainsText: 0}.newTable
    var rulesWithExtensions = 0
    for format in sheet.conditionalFormatting:
      for rule in format.rules:
        counts[rule.kind].inc
        if rule.hasExtensions: inc rulesWithExtensions
    doAssert counts[xcfColorScale] == 10
    doAssert counts[xcfDataBar] == 3
    doAssert counts[xcfIconSet] == 3
    doAssert counts[xcfCellIs] == 1
    doAssert counts[xcfExpression] == 1
    doAssert counts[xcfTop10] == 2
    doAssert counts[xcfAboveAverage] == 7
    doAssert counts[xcfDuplicateValues] == 1
    doAssert counts[xcfUniqueValues] == 1
    doAssert counts[xcfContainsText] == 1
    doAssert rulesWithExtensions == 3

    let scale = findFormat(sheet, "A1:A1048576")
    doAssert scale.rules.len == 1
    let scaleRule = scale.rules[0]
    doAssert scaleRule.kind == xcfColorScale
    doAssert scaleRule.priority == 30
    doAssert scaleRule.colorScale.cfvos.len == 2
    doAssert scaleRule.colorScale.cfvos[0].kind == xcfvoMin
    doAssert scaleRule.colorScale.cfvos[1].kind == xcfvoMax
    doAssert scaleRule.colorScale.colors[0].rgb == "FFFF7128"
    doAssert scaleRule.colorScale.colors[1].rgb == "FFFFEF9C"

    let bar = findFormat(sheet, "K1:K10").rules[0]
    doAssert bar.kind == xcfDataBar
    doAssert bar.priority == 20
    doAssert bar.dxfId == -1
    doAssert bar.hasExtensions
    doAssert bar.dataBar.showValue
    doAssert bar.dataBar.cfvos.len == 2
    doAssert bar.dataBar.cfvos[0].kind == xcfvoMin
    doAssert bar.dataBar.cfvos[1].kind == xcfvoMax
    doAssert bar.dataBar.color.rgb == "FF638EC6"

    let hiddenBar = findFormat(sheet, "L1:L10").rules[0]
    doAssert not hiddenBar.dataBar.showValue

    let plainIcons = findFormat(sheet, "N1:N10").rules[0]
    doAssert plainIcons.kind == xcfIconSet
    doAssert plainIcons.iconSet.iconSet == ""
    doAssert plainIcons.iconSet.showValue
    doAssert plainIcons.iconSet.cfvos.len == 3
    doAssert plainIcons.iconSet.cfvos[0].kind == xcfvoPercent

    let reversedIcons = findFormat(sheet, "O1:O10").rules[0]
    doAssert reversedIcons.iconSet.iconSet == "4ArrowsGray"
    doAssert not reversedIcons.iconSet.showValue
    doAssert reversedIcons.iconSet.reverse
    doAssert reversedIcons.iconSet.cfvos.len == 4
    doAssert reversedIcons.iconSet.cfvos[1].kind == xcfvoNum
    doAssert reversedIcons.iconSet.cfvos[1].value == "2"

    let cellRule = findFormat(sheet, "R1:R10").rules[0]
    doAssert cellRule.kind == xcfCellIs
    doAssert cellRule.operator == xcfopBetween
    doAssert cellRule.dxfId == 26
    doAssert cellRule.priority == 13
    doAssert cellRule.formulas == @["2", "7"]

    let expression = findFormat(sheet, "AD1:AD10").rules[0]
    doAssert expression.kind == xcfExpression
    doAssert expression.formulas == @["AD1>3"]

    let textRule = findFormat(sheet, "Q1:Q10").rules[0]
    doAssert textRule.kind == xcfContainsText
    doAssert textRule.operator == xcfopContainsText
    doAssert textRule.text == "3"
    doAssert textRule.formulas.len == 1

    let percentRule = findFormat(sheet, "S1:S10").rules[0]
    doAssert percentRule.kind == xcfTop10
    doAssert percentRule.percent
    doAssert not percentRule.bottom
    doAssert percentRule.rank == 10

    let bottomRule = findFormat(sheet, "T1:T10").rules[0]
    doAssert bottomRule.kind == xcfTop10
    doAssert not bottomRule.percent
    doAssert bottomRule.bottom
    doAssert bottomRule.rank == 4

    doAssert findFormat(sheet, "U1:U10").rules[0].kind == xcfAboveAverage
    let belowRule = findFormat(sheet, "V1:V10").rules[0]
    doAssert not belowRule.aboveAverage
    doAssert not belowRule.equalAverage
    doAssert belowRule.stdDev == -1
    doAssert findFormat(sheet, "W1:W10").rules[0].equalAverage
    let stdDevRule = findFormat(sheet, "AA1:AA10").rules[0]
    doAssert stdDevRule.stdDev == 2
    doAssert findFormat(sheet, "AB1:AB10").rules[0].kind == xcfDuplicateValues
    doAssert findFormat(sheet, "AC1:AC10").rules[0].kind == xcfUniqueValues
  finally:
    reader.close()

proc testFixtureParity(root: string) =
  let source = root / FormattingFixture
  var formats: seq[XlsxConditionalFormatting] = @[]
  var extensions = ""
  block:
    let reader = openReader(source)
    defer: reader.close()
    let sheet = reader.sheet(0)
    for item in sheet.conditionalFormatting:
      var format = item
      if format.rules[0].kind == xcfDataBar and format.rules[0].hasExtensions:
        format.rules[0].extensionXml = ruleExtensionFragment(source,
                                                              format.sqref)
      formats.add format
    extensions = extensionFragment(source)

  let path = tempPath("parity")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setConditionalFormatting(formats)
  writer.setWorksheetExtensions(extensions)
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

  for format in formats:
    doAssert sameXml(parseXmlString(fragmentBySqref(source, format.sqref)),
                     parseXmlString(fragmentBySqref(path, format.sqref))),
      "XML parity failed for " & format.sqref
  doAssert sameXml(parseXmlString(extensionFragment(source)),
                   parseXmlString(extensionFragment(path)))

  let generated = openReader(path)
  try:
    let sheet = generated.sheet(0)
    doAssert sheet.conditionalFormatting.len == formats.len
    doAssert sheet.conditionalFormatting.len == 30
    doAssert sheet.hasExtensions
    doAssert findFormat(sheet, "R1:R10").rules[0].formulas == @["2", "7"]
    doAssert findFormat(sheet, "S1:S10").rules[0].percent
    doAssert not findFormat(sheet, "V1:V10").rules[0].aboveAverage
    doAssert findFormat(sheet, "AA1:AA10").rules[0].stdDev == 2
  finally:
    generated.close()
  removeFile(path)

proc testEscapedRoundTrip() =
  let path = tempPath("escaped")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setConditionalFormatting(@[XlsxConditionalFormatting(
    sqref: "A1:A10",
    rules: @[XlsxCfRule(
      kind: xcfExpression,
      priority: 1,
      formulas: @["IF(A1>3,\"x & y\",\"z < w\")"]
    )]
  )])
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

  let generated = openReader(path)
  try:
    let rule = generated.sheet(0).conditionalFormatting[0].rules[0]
    doAssert rule.kind == xcfExpression
    doAssert rule.formulas == @["IF(A1>3,\"x & y\",\"z < w\")"]
  finally:
    generated.close()
  removeFile(path)

proc testCustomCfvoType() =
  let path = tempPath("cfvo")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setConditionalFormatting(@[XlsxConditionalFormatting(
    sqref: "B1:B10",
    rules: @[XlsxCfRule(
      kind: xcfColorScale,
      priority: 2,
      colorScale: XlsxCfColorScale(
        cfvos: @[
          XlsxCfvo(kind: xcfvoNone, typeText: "custom", value: "1<2"),
          XlsxCfvo(kind: xcfvoMax)
        ],
        colors: @[
          XlsxCfColor(theme: "6"),
          XlsxCfColor(indexed: "12", tint: "-0.25")
        ]
      )
    )]
  )])
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

  let generated = openReader(path)
  try:
    let scale = generated.sheet(0).conditionalFormatting[0].rules[0].colorScale
    doAssert scale.cfvos[0].kind == xcfvoNone
    doAssert scale.cfvos[0].typeText == "custom"
    doAssert scale.cfvos[0].value == "1<2"
    doAssert scale.cfvos[1].kind == xcfvoMax
    doAssert scale.colors[0].theme == "6"
    doAssert scale.colors[1].indexed == "12"
    doAssert scale.colors[1].tint == "-0.25"
  finally:
    generated.close()
  removeFile(path)

proc testValidation() =
  let path = tempPath("invalid")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  try:
    expectWriteError(proc() = writer.setConditionalFormatting(@[]))
    expectWriteError(proc() = writer.setConditionalFormatting(@[
      XlsxConditionalFormatting(sqref: "")]))
    expectWriteError(proc() = writer.setConditionalFormatting(@[
      XlsxConditionalFormatting(sqref: "A1,,B2", rules: @[
        XlsxCfRule(kind: xcfCellIs)])]))
    expectWriteError(proc() = writer.setConditionalFormatting(@[
      XlsxConditionalFormatting(sqref: "A1")]))
    expectWriteError(proc() = writer.setConditionalFormatting(@[
      XlsxConditionalFormatting(sqref: "A1", rules: @[
        XlsxCfRule(kind: xcfUnknown, typeText: "futureRule", priority: 1)])]))
    expectWriteError(proc() = writer.setConditionalFormatting(@[
      XlsxConditionalFormatting(sqref: "A1", rules: @[
        XlsxCfRule(kind: xcfColorScale, priority: 1)])]))
    expectWriteError(proc() = writer.setConditionalFormatting(@[
      XlsxConditionalFormatting(sqref: "A1", rules: @[
        XlsxCfRule(kind: xcfExpression, priority: 1,
                 extensionXml: "<?xml version=\"1.0\"?>")])]))
    expectWriteError(proc() = writer.setWorksheetExtensions("<mergeCells/>"))
    writer.setConditionalFormatting(@[XlsxConditionalFormatting(
      sqref: "A1", rules: @[XlsxCfRule(kind: xcfExpression, priority: 1,
        formulas: @["TRUE"])])])
    writer.writeRow(1, @[numberCell(1)])
  finally:
    writer.close()

  let generated = openReader(path)
  try:
    doAssert generated.sheet(0).conditionalFormatting.len == 1
  finally:
    generated.close()
  removeFile(path)

proc testLegacyPreservation(root: string) =
  let source = root / FormattingFixture
  let before = formattingFragments(source)
  let extension = extensionFragment(source)
  let path = tempPath("legacy")
  var workbook = openWorkbook(source)
  workbook[1]["A1"] = "changed"
  workbook.save(path)

  let after = formattingFragments(path)
  doAssert before.len == after.len
  for i in 0 ..< before.len:
    doAssert sameXml(parseXmlString(before[i]), parseXmlString(after[i]))
  doAssert sameXml(parseXmlString(extension),
                   parseXmlString(extensionFragment(path)))
  let loaded = openWorkbook(path)
  doAssert loaded[1]["A1"].value.asString == "changed"
  removeFile(path)

when isMainModule:
  let root = repoRoot()
  testFixtureRead(root)
  testFixtureParity(root)
  testEscapedRoundTrip()
  testCustomCfvoType()
  testValidation()
  testLegacyPreservation(root)
  echo "tests/unit/tconditionalFormatting.nim: OK"
