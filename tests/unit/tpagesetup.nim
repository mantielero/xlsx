## Unit tests for Phase 5.2d page setup, margins and headers/footers.
##
## The streaming reader exposes typed `<printOptions>`, `<pageMargins>`,
## `<pageSetup>` and `<headerFooter>` metadata. The writer emits the same
## elements through their schema slots and stores header/footer codes in
## decoded form, escaping them exactly once. The legacy path keeps existing
## page fragments as raw DOM subtrees.

import std/[options, os, strutils]
import ../../src/xlsx
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/xmlio/spandom
import ../../src/xlsx/zipio
import ../../tools/xmlcmp

const
  DateFixture = "tests/fixtures/calamine/date.xlsx"
  HideUnhide = "tests/fixtures/closedxml/HideUnhide.xlsx"
  Namespaced = "tests/fixtures/calamine/richtext-namespaced.xlsx"
  Strict = "tests/fixtures/apache_poi/SampleSS.strict.xlsx"

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string): string =
  getTempDir() / "xl-pagesetup-" & name & ".xlsx"

proc partText(path, part: string): string =
  let zip = openZip(path)
  defer: zip.close()
  zip.readEntry(part)

proc fragment(path, name: string; part = "xl/worksheets/sheet1.xml"): string =
  let doc = parseSpandom(partText(path, part))
  let node = doc.root.findChild(name)
  if node == nil: "" else: doc.serializeNode(node)

proc nestedFragment(path, parent, child: string;
                    part = "xl/worksheets/sheet1.xml"): string =
  let doc = parseSpandom(partText(path, part))
  let parentNode = doc.root.findChild(parent)
  if parentNode == nil:
    return ""
  let node = parentNode.findChild(child)
  if node == nil: "" else: doc.serializeNode(node)

proc expectWriteError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxWriteError"
  except XlsxWriteError:
    discard

proc testDateFixture(root: string) =
  let reader = openReader(root / DateFixture)
  try:
    let sheet = reader.sheet(0)
    doAssert sheet.printOptions.isSome
    doAssert sheet.pageMargins.isSome
    doAssert sheet.pageSetup.isSome
    doAssert sheet.headerFooter.isSome
    let options = sheet.printOptions.get
    doAssert not options.headings
    doAssert not options.gridLines
    doAssert options.gridLinesSet
    doAssert not options.horizontalCentered
    doAssert not options.verticalCentered

    let margins = sheet.pageMargins.get
    doAssert margins.left == 0.7875
    doAssert margins.right == 0.7875
    doAssert margins.top == 1.05277777777778
    doAssert margins.bottom == 1.05277777777778
    doAssert margins.header == 0.7875
    doAssert margins.footer == 0.7875

    let setup = sheet.pageSetup.get
    doAssert setup.paperSize == 9
    doAssert setup.scale == 100
    doAssert setup.fitToWidth == 1
    doAssert setup.fitToHeight == 1
    doAssert setup.firstPageNumber == 1
    doAssert setup.useFirstPageNumber
    doAssert setup.horizontalDpi == 300
    doAssert setup.verticalDpi == 300
    doAssert setup.copies == 1
    doAssert setup.orientation == xoPortrait
    doAssert setup.pageOrder == xpoDownThenOver
    doAssert not setup.blackAndWhite
    doAssert not setup.draft
    doAssert setup.cellComments == "none"
    doAssert setup.errors == ""
    doAssert setup.relationshipId == ""

    let headerFooter = sheet.headerFooter.get
    doAssert not headerFooter.differentFirst
    doAssert not headerFooter.differentOddEven
    doAssert headerFooter.alignWithMargins
    doAssert headerFooter.scaleWithDoc
    doAssert headerFooter.oddHeader ==
      "&C&\"Times New Roman,Обычный\"&12&A"
    doAssert headerFooter.oddFooter ==
      "&C&\"Times New Roman,Обычный\"&12Page &P"
    doAssert headerFooter.evenHeader == ""
    doAssert headerFooter.firstFooter == ""
  finally:
    reader.close()

proc testPrefixedFixtures(root: string) =
  block:
    let reader = openReader(root / HideUnhide)
    try:
      let sheet = reader.sheet(0)
      let options = sheet.printOptions.get
      doAssert options.gridLinesSet
      let margins = sheet.pageMargins.get
      doAssert margins.left == 0.75
      doAssert margins.bottom == 0.5
      doAssert margins.header == 0.5
      let setup = sheet.pageSetup.get
      doAssert setup.paperSize == 1
      doAssert setup.scale == 100
      doAssert setup.orientation == xoDefault
      doAssert setup.pageOrder == xpoDownThenOver
      doAssert setup.cellComments == "none"
      doAssert setup.errors == "displayed"
      doAssert setup.fitToWidth == -1
      doAssert sheet.headerFooter.isSome
      doAssert sheet.headerFooter.get.oddHeader == ""
    finally:
      reader.close()

  block:
    let reader = openReader(root / Namespaced)
    try:
      let sheet = reader.sheet(0)
      let margins = sheet.pageMargins.get
      doAssert margins.left == 0.7
      doAssert margins.header == 0.3
      let setup = sheet.pageSetup.get
      doAssert setup.orientation == xoPortrait
      doAssert setup.horizontalDpi == 0
      doAssert setup.verticalDpi == 0
      doAssert setup.relationshipId == "rId1"
      doAssert setup.paperSize == -1
    finally:
      reader.close()

  block:
    let reader = openReader(root / Strict)
    try:
      let sheet = reader.sheet(0)
      let margins = sheet.pageMargins.get
      doAssert margins.left == 0.7
      doAssert margins.footer == 0.3
      let setup = sheet.pageSetup.get
      doAssert setup.paperSize == 0
      doAssert setup.orientation == xoPortrait
      doAssert setup.horizontalDpi == 0
      doAssert setup.verticalDpi == 0
      doAssert setup.copies == 0
      doAssert setup.pageOrder == xpoUnspecified
    finally:
      reader.close()

proc testTypedRoundTrip(root: string) =
  let source = root / DateFixture
  let path = tempPath("typed")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  var headerFooter: XlsxHeaderFooter
  var pageSetup: XlsxPageSetup
  var pageMargins: XlsxPageMargins
  var printOptions: XlsxPrintOptions
  block:
    let reader = openReader(source)
    defer: reader.close()
    let sheet = reader.sheet(0)
    printOptions = sheet.printOptions.get
    pageMargins = sheet.pageMargins.get
    pageSetup = sheet.pageSetup.get
    headerFooter = sheet.headerFooter.get

  writer.setPrintOptions(printOptions)
  writer.setPageMargins(pageMargins)
  writer.setPageSetup(pageSetup)
  writer.setHeaderFooter(headerFooter)
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

  let xml = partText(path, "xl/worksheets/sheet1.xml")
  doAssert xml.contains("&amp;C&amp;\"Times New Roman,Обычный\"&amp;12&amp;A")
  doAssert not xml.contains("&amp;amp;")

  let generated = openReader(path)
  try:
    let sheet = generated.sheet(0)
    doAssert sheet.printOptions.get == printOptions
    doAssert sheet.pageMargins.get == pageMargins
    doAssert sheet.pageSetup.get == pageSetup
    doAssert sheet.headerFooter.get == headerFooter
  finally:
    generated.close()

  # Header and footer text is compared as XML after decoding, so the exact
  # quoting style of the reference generator is irrelevant.
  doAssert sameXml(parseXmlString(nestedFragment(source, "headerFooter", "oddHeader")),
                   parseXmlString(nestedFragment(path, "headerFooter", "oddHeader")))
  doAssert sameXml(parseXmlString(nestedFragment(source, "headerFooter", "oddFooter")),
                   parseXmlString(nestedFragment(path, "headerFooter", "oddFooter")))
  removeFile(path)

proc testStrictParity(root: string) =
  let source = root / Strict
  let path = tempPath("parity")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  var pageSetup: XlsxPageSetup
  var pageMargins: XlsxPageMargins
  block:
    let reader = openReader(source)
    defer: reader.close()
    let sheet = reader.sheet(0)
    pageSetup = sheet.pageSetup.get
    pageMargins = sheet.pageMargins.get
  writer.setPageMargins(pageMargins)
  writer.setPageSetup(pageSetup)
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

  doAssert sameXml(parseXmlString(fragment(source, "pageMargins")),
                   parseXmlString(fragment(path, "pageMargins")))
  doAssert sameXml(parseXmlString(fragment(source, "pageSetup")),
                   parseXmlString(fragment(path, "pageSetup")))
  removeFile(path)

proc testEscapingAndValidation() =
  let path = tempPath("escape")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  let header = "&C&\"Courier New\"&12A & B < C > D"
  let footer = "&RPage &P of &N"
  try:
    expectWriteError(proc() = writer.setPageMargins(
      XlsxPageMargins(left: -1, right: 0.5, top: 0.5, bottom: 0.5,
                    header: 0.5, footer: 0.5)))
    expectWriteError(proc() = writer.setHeaderFooter(
      XlsxHeaderFooter(oddHeader: "\x01")))
    writer.setPrintOptions(XlsxPrintOptions(headings: true))
    writer.setPageMargins(XlsxPageMargins(left: 0.5, right: 0.5, top: 0.5,
      bottom: 0.5, header: 0.25, footer: 0.25))
    writer.setPageSetup(XlsxPageSetup(paperSize: 9, scale: 100,
      orientation: xoLandscape, pageOrder: xpoOverThenDown,
      cellComments: "asDisplayed", errors: "displayed",
      relationshipId: "rId7"))
    writer.setHeaderFooter(XlsxHeaderFooter(differentFirst: true,
      oddHeader: header, oddFooter: footer, evenHeader: "&LEven",
      firstFooter: "&CFirst"))
    expectWriteError(proc() = writer.setPageMargins(
      XlsxPageMargins(left: 0.5, right: 0.5, top: 0.5, bottom: 0.5,
                    header: 0.5, footer: 0.5)))
    writer.writeRow(1, @[numberCell(1)])
  finally:
    writer.close()

  let xml = partText(path, "xl/worksheets/sheet1.xml")
  doAssert xml.contains("<printOptions headings=\"1\"/>")
  doAssert xml.contains("orientation=\"landscape\"")
  doAssert xml.contains("pageOrder=\"overThenDown\"")
  doAssert xml.contains("xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId7\"")
  doAssert xml.contains("&amp;C&amp;\"Courier New\"&amp;12A &amp; B &lt; C &gt; D")
  doAssert not xml.contains("&amp;amp;")

  let generated = openReader(path)
  try:
    let value = generated.sheet(0).headerFooter.get
    doAssert value.differentFirst
    doAssert value.oddHeader == header
    doAssert value.oddFooter == footer
    doAssert value.evenHeader == "&LEven"
    doAssert value.firstFooter == "&CFirst"
    let setup = generated.sheet(0).pageSetup.get
    doAssert setup.orientation == xoLandscape
    doAssert setup.pageOrder == xpoOverThenDown
    doAssert setup.cellComments == "asDisplayed"
    doAssert setup.relationshipId == "rId7"
  finally:
    generated.close()
  removeFile(path)

proc testLegacyPreservation(root: string) =
  let source = root / DateFixture
  let names = ["printOptions", "pageMargins", "pageSetup", "headerFooter"]
  var before: seq[string] = @[]
  for name in names:
    before.add fragment(source, name)

  let path = tempPath("legacy")
  var workbook = openWorkbook(source)
  workbook[1]["A1"] = "changed"
  workbook.save(path)

  # The legacy DOM reorders attributes when it re-serialises the worksheet,
  # but the page fragments keep their elements, attributes and text.
  for i, name in names:
    doAssert sameXml(parseXmlString(before[i]), parseXmlString(fragment(path, name))),
      name & " changed on save"

  removeFile(path)

when isMainModule:
  let root = repoRoot()
  testDateFixture(root)
  testPrefixedFixtures(root)
  testTypedRoundTrip(root)
  testStrictParity(root)
  testEscapingAndValidation()
  testLegacyPreservation(root)
  echo "tests/unit/tpagesetup.nim: OK"
