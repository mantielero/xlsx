## Unit tests for Phase 5.3a typed data validation.
##
## The streaming reader exposes `<dataValidations>` rules with typed constraint,
## operator, prompt, error and decoded formula fields. The writer emits one
## schema-ordered `<dataValidations>` container and escapes formulas and text
## exactly once. The licensed libxlsxwriter fixture supplies the XML parity
## reference; the remaining rule types are generated in memory.

import std/os
import ../../src/xlsx
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/xmlio/spandom
import ../../src/xlsx/zipio
import ../../tools/xmlcmp

const
  ValidationFixture = "tests/fixtures/libxlsxwriter/data_validation01.xlsx"
  ExtensionNamespace =
    "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string): string =
  getTempDir() / "xl-validations-" & name & ".xlsx"

proc partText(path, part: string): string =
  let zip = openZip(path)
  defer: zip.close()
  zip.readEntry(part)

proc fragment(path, name: string; part = "xl/worksheets/sheet1.xml"): string =
  let doc = parseSpandom(partText(path, part))
  let node = doc.root.findChild(name)
  if node == nil: "" else: doc.serializeNode(node)

proc expectWriteError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxWriteError"
  except XlsxWriteError:
    discard

proc testFixtureRead(root: string) =
  let reader = openReader(root / ValidationFixture)
  try:
    let sheet = reader.sheet(0)
    doAssert sheet.dataValidations.len == 1
    let rule = sheet.dataValidations[0]
    doAssert rule.sqref == "C2"
    doAssert rule.kind == xdvList
    doAssert rule.operator == xdvoNone
    doAssert rule.allowBlank
    doAssert not rule.showDropDown
    doAssert rule.showInputMessage
    doAssert rule.showErrorMessage
    doAssert rule.promptTitle == ""
    doAssert rule.prompt == ""
    doAssert rule.errorTitle == ""
    doAssert rule.error == ""
    doAssert rule.errorStyle == xdveStop
    doAssert rule.formula1 == "\"Foo,Bar,Baz\""
    doAssert rule.formula2 == ""
    doAssert not rule.hasExtensions
  finally:
    reader.close()

proc testFixtureParity(root: string) =
  let source = root / ValidationFixture
  var rule: XlsxDataValidation
  block:
    let reader = openReader(source)
    defer: reader.close()
    rule = reader.sheet(0).dataValidations[0]

  let path = tempPath("parity")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setDataValidations(@[rule])
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

  doAssert sameXml(parseXmlString(fragment(source, "dataValidations")),
                   parseXmlString(fragment(path, "dataValidations")))
  removeFile(path)

proc testGeneratedRules() =
  let extension = "<extLst xmlns:x14=\"" & ExtensionNamespace &
    "\"><x14:ext uri=\"test\"/></extLst>"
  let whole = XlsxDataValidation(
    sqref: "B2:B10,D2",
    kind: xdvWhole,
    operator: xdvoBetween,
    allowBlank: true,
    showInputMessage: true,
    showErrorMessage: true,
    promptTitle: "Score",
    prompt: "A & B < C",
    errorTitle: "Bad",
    error: "Use >= 1",
    errorStyle: xdveWarning,
    formula1: "1",
    formula2: "10"
  )
  let custom = XlsxDataValidation(
    sqref: "E2:E5",
    kind: xdvCustom,
    formula1: "ISNUMBER($E2)",
    extensionXml: extension
  )

  let path = tempPath("generated")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setDataValidations(@[whole, custom])
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

  let expected = "<dataValidations count=\"2\">" &
    "<dataValidation type=\"whole\" operator=\"between\" allowBlank=\"1\"" &
    " showInputMessage=\"1\" showErrorMessage=\"1\" errorStyle=\"warning\"" &
    " promptTitle=\"Score\" prompt=\"A &amp; B &lt; C\" errorTitle=\"Bad\"" &
    " error=\"Use &gt;= 1\" sqref=\"B2:B10,D2\">" &
    "<formula1>1</formula1><formula2>10</formula2></dataValidation>" &
    "<dataValidation type=\"custom\" sqref=\"E2:E5\">" &
    "<formula1>ISNUMBER($E2)</formula1>" & extension &
    "</dataValidation></dataValidations>"
  doAssert sameXml(parseXmlString(expected),
                   parseXmlString(fragment(path, "dataValidations")))

  let generated = openReader(path)
  try:
    let rules = generated.sheet(0).dataValidations
    doAssert rules.len == 2
    doAssert rules[0].sqref == whole.sqref
    doAssert rules[0].kind == whole.kind
    doAssert rules[0].operator == whole.operator
    doAssert rules[0].allowBlank == whole.allowBlank
    doAssert rules[0].showDropDown == whole.showDropDown
    doAssert rules[0].showInputMessage == whole.showInputMessage
    doAssert rules[0].showErrorMessage == whole.showErrorMessage
    doAssert rules[0].promptTitle == whole.promptTitle
    doAssert rules[0].prompt == whole.prompt
    doAssert rules[0].errorTitle == whole.errorTitle
    doAssert rules[0].error == whole.error
    doAssert rules[0].errorStyle == whole.errorStyle
    doAssert rules[0].formula1 == whole.formula1
    doAssert rules[0].formula2 == whole.formula2
    doAssert rules[1].sqref == custom.sqref
    doAssert rules[1].kind == xdvCustom
    doAssert rules[1].formula1 == custom.formula1
    doAssert rules[1].hasExtensions
  finally:
    generated.close()
  removeFile(path)

proc testAllRuleTypes() =
  let types = [xdvNone, xdvWhole, xdvDecimal, xdvDate, xdvTime,
               xdvTextLength, xdvList, xdvCustom]
  let operators = [xdvoNone, xdvoBetween, xdvoNotBetween, xdvoEqual,
                   xdvoNotEqual, xdvoGreaterThan, xdvoLessThan,
                   xdvoGreaterThanOrEqual, xdvoLessThanOrEqual]
  var rules: seq[XlsxDataValidation] = @[]
  for i, kind in types:
    rules.add XlsxDataValidation(
      sqref: "A" & $(i + 1),
      kind: kind,
      operator: operators[i],
      formula1: "F" & $i
    )

  let path = tempPath("types")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setDataValidations(rules)
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

  let generated = openReader(path)
  try:
    let read = generated.sheet(0).dataValidations
    doAssert read.len == rules.len
    for i, rule in read:
      doAssert rule.kind == types[i]
      doAssert rule.operator == operators[i]
      doAssert rule.formula1 == "F" & $i
  finally:
    generated.close()
  removeFile(path)

proc testValidation() =
  let path = tempPath("invalid")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  try:
    expectWriteError(proc() = writer.setDataValidations(@[]))
    expectWriteError(proc() = writer.setDataValidations(@[
      XlsxDataValidation(sqref: "")]))
    expectWriteError(proc() = writer.setDataValidations(@[
      XlsxDataValidation(sqref: "B2,,C3")]))
    expectWriteError(proc() = writer.setDataValidations(@[
      XlsxDataValidation(sqref: "B2", extensionXml: "<mergeCells/>")]))
    expectWriteError(proc() = writer.setDataValidations(@[
      XlsxDataValidation(sqref: "B2", extensionXml: "<?xml version=\"1.0\"?>")]))
    writer.setDataValidations(@[XlsxDataValidation(
      sqref: "B2", kind: xdvList, formula1: "\"A,B\"")])
    writer.writeRow(1, @[numberCell(1)])
  finally:
    writer.close()

  let generated = openReader(path)
  try:
    doAssert generated.sheet(0).dataValidations.len == 1
  finally:
    generated.close()
  removeFile(path)

proc testLegacyPreservation(root: string) =
  let source = root / ValidationFixture
  let before = fragment(source, "dataValidations")
  let path = tempPath("legacy")
  var workbook = openWorkbook(source)
  workbook[1]["A1"] = "changed"
  workbook.save(path)

  # The legacy DOM reorders attributes when re-serialising the worksheet,
  # but the validation element keeps its rules, values and text.
  doAssert sameXml(parseXmlString(before),
                   parseXmlString(fragment(path, "dataValidations")))
  let loaded = openWorkbook(path)
  doAssert loaded[1]["A1"].value.asString == "changed"
  removeFile(path)

when isMainModule:
  let root = repoRoot()
  testFixtureRead(root)
  testFixtureParity(root)
  testGeneratedRules()
  testAllRuleTypes()
  testValidation()
  testLegacyPreservation(root)
  echo "tests/unit/tdataValidations.nim: OK"
