## Tests for Phase 5.9 document properties.
##
## Core, extended and custom properties must survive a legacy cell edit byte for
## byte, including fields outside the legacy 13-field typed view. The streaming
## reader and writer expose typed values with XML parity against licensed parts.

import std/[os, strutils, times]
import ../../src/xlsx
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/opc
import ../../src/xlsx/zipio
import ../../src/xlsx/zipwriter
import ../../tools/xmlcmp

const
  LegacyPropertyFixtures = [
    "tests/fixtures/calamine/date_1904.xlsx",
    "tests/fixtures/openpyxl/sample.xlsx"
  ]
  StrictPropertyFixture = "tests/fixtures/apache_poi/SampleSS.strict.xlsx"
  PropertyParts = ["docProps/core.xml", "docProps/app.xml"]
  CustomPropertiesXml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""" &
    """<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" """ &
    """xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">""" &
    """<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Reviewer">""" &
    """<vt:lpwstr>Alice &amp; Bob</vt:lpwstr></property>""" &
    """<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="Score">""" &
    """<vt:r8>4.5</vt:r8></property></Properties>"""

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string): string =
  getTempDir() / "xl-docprops-" & name

proc partText(path, part: string): string =
  let zip = openZip(path)
  defer: zip.close()
  zip.readEntry(part)

proc hasPart(path, part: string): bool =
  let zip = openZip(path)
  defer: zip.close()
  zip.hasEntry(part)

proc partContentType(path, part: string): string =
  let pkg = openPackage(path)
  defer: pkg.close()
  pkg.part(part).contentType

proc editAndSave(source, path: string) =
  var workbook = openWorkbook(source)
  workbook[1]["A1"] = "Changed"
  workbook.save(path)

proc makeCustomSource(root: string): string =
  ## Add custom properties to a licensed workbook with a minimal custom part.
  let source = root / "tests/fixtures/calamine/date_1904.xlsx"
  result = tempPath("custom-source.xlsx")
  let zip = openZip(source)
  defer: zip.close()
  var writer = openZipWriter(result)
  for entry in zip.entries:
    if entry.kind != zkFile: continue
    var content = zip.readEntry(entry.name)
    case entry.name
    of "[Content_Types].xml":
      doAssert content.find("</Types>") > 0
      content = content.replace("</Types>",
        """<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>""" &
        "</Types>")
    of "_rels/.rels":
      doAssert content.find("</Relationships>") > 0
      content = content.replace("</Relationships>",
        """<Relationship Id="rIdCustom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>""" &
        "</Relationships>")
    of "docProps/custom.xml":
      content = CustomPropertiesXml
    else: discard
    writer.addEntry(entry.name, content, stored = true)
  writer.close()

proc assertPropertiesPreserved(source, path: string) =
  for part in PropertyParts:
    doAssert partText(path, part) == partText(source, part), "changed " & part

proc testLegacyPreservation(root: string) =
  for fixture in LegacyPropertyFixtures:
    let source = root / fixture
    let path = tempPath("legacy-" & lastPathPart(fixture))
    editAndSave(source, path)
    assertPropertiesPreserved(source, path)
    removeFile(path)

  let source = makeCustomSource(root)
  let path = tempPath("legacy-custom.xlsx")
  editAndSave(source, path)
  doAssert partText(path, "docProps/custom.xml") == CustomPropertiesXml
  doAssert hasPart(path, "docProps/custom.xml")
  removeFile(source)
  removeFile(path)

proc testOpcPreservation(root: string) =
  ## Strict OOXML property parts are opaque to the legacy editor; the OPC layer
  ## must still copy them verbatim when the package is saved.
  let source = root / StrictPropertyFixture
  let path = tempPath("strict-opc.xlsx")
  let pkg = openPackage(source)
  pkg.save(path)
  pkg.close()
  assertPropertiesPreserved(source, path)
  let reader = openReader(path)
  defer: reader.close()
  doAssert reader.sheet(0).name.len > 0
  removeFile(path)

proc hasEmptyElement(xml, name: string): bool =
  xml.contains("<" & name & "></" & name & ">") or
    xml.contains("<" & name & "/>") or
    xml.contains("<" & name & " />")

proc testTypedReading(root: string) =
  let transitional = openReader(root / "tests/fixtures/openpyxl/sample.xlsx")
  doAssert transitional.properties.creator == "xl-fixture"
  doAssert transitional.properties.application == "Microsoft Macintosh Excel"
  doAssert transitional.properties.company == "None"
  doAssert transitional.properties.hasCreated
  doAssert transitional.properties.created.utc ==
    parse("2017-05-02T15:02:26Z", "yyyy-MM-dd'T'HH:mm:ss'Z'", utc())
  doAssert transitional.properties.hasModified
  doAssert transitional.properties.modified.utc ==
    parse("2017-05-02T15:21:36Z", "yyyy-MM-dd'T'HH:mm:ss'Z'", utc())
  doAssert transitional.properties.custom.len == 0
  transitional.close()

  let strict = openReader(root / "tests/fixtures/apache_poi/SampleSS.strict.xlsx")
  doAssert strict.properties.title == "Sample Spreadsheet"
  doAssert strict.properties.subject == "Spreadsheet for testing"
  doAssert strict.properties.keywords == "Testing Sample Formulas"
  doAssert strict.properties.creator == "xl-fixture"
  doAssert strict.properties.description ==
    "This is a sample spreadsheet, for use when testing things"
  doAssert strict.properties.application == "Microsoft Excel"
  strict.close()

  let source = makeCustomSource(root)
  let reader = openReader(source)
  doAssert reader.properties.custom.len == 2
  doAssert reader.properties.custom[0].name == "Reviewer"
  doAssert reader.properties.custom[0].text == "Alice & Bob"
  doAssert reader.properties.custom[0].kind == dpText
  doAssert reader.properties.custom[1].name == "Score"
  doAssert reader.properties.custom[1].text == "4.5"
  doAssert reader.properties.custom[1].kind == dpNumber
  reader.close()

  let minimal = openReader(source,
    XlsxReaderOptions(readDocumentProperties: false))
  doAssert minimal.properties.title == ""
  doAssert minimal.properties.custom.len == 0
  minimal.close()
  removeFile(source)

proc testChangedProperties(root: string) =
  ## Changing one typed field must not drop fields outside the 13-field view.
  let source = root / "tests/fixtures/calamine/date_1904.xlsx"
  let path = tempPath("changed-core.xlsx")
  var workbook = openWorkbook(source)
  workbook.setTitle("New title")
  workbook.save(path)
  let core = partText(path, "docProps/core.xml")
  doAssert "<dc:title>New title</dc:title>" in core
  doAssert "<dc:language>en-US</dc:language>" in core
  doAssert "<cp:revision>6</cp:revision>" in core
  doAssert hasEmptyElement(core, "dc:subject")
  doAssert hasEmptyElement(core, "dc:description")
  removeFile(path)

proc testTypedWriting(root: string) =
  let path = tempPath("written.xlsx")
  var props = XlsxDocumentProperties(
    title: "Quarterly & Costs <Q3>",
    subject: "Sample \"subject\"",
    creator: "Alice & Bob",
    keywords: "alpha, beta",
    description: "Line 1\nLine 2",
    lastModifiedBy: "Carol",
    created: parse("2020-01-02T03:04:05Z", "yyyy-MM-dd'T'HH:mm:ss'Z'", utc()),
    hasCreated: true,
    modified: parse("2021-06-07T08:09:10Z", "yyyy-MM-dd'T'HH:mm:ss'Z'", utc()),
    hasModified: true,
    category: "Reports",
    contentStatus: "Draft",
    application: "xl",
    manager: "Dana",
    company: "Example Ltd")
  props.custom.add XlsxCustomProperty(name: "Reviewer",
    text: "Alice & Bob", kind: dpText)
  props.custom.add XlsxCustomProperty(name: "Score", text: "4.5",
    kind: dpNumber, number: 4.5)
  props.custom.add XlsxCustomProperty(name: "Approved", text: "true",
    kind: dpBoolean, boolean: true)
  props.custom.add XlsxCustomProperty(name: "Due", text: "2026-01-31T00:00:00Z",
    kind: dpDate)

  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setProperties(props)
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

  let expectedCore = """<?xml version="1.0" encoding="UTF-8" ?>""" &
    """<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" """ &
    """xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" """ &
    """xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">""" &
    """<dc:title>Quarterly &amp; Costs &lt;Q3&gt;</dc:title>""" &
    """<dc:subject>Sample &quot;subject&quot;</dc:subject>""" &
    """<dc:creator>Alice &amp; Bob</dc:creator>""" &
    """<cp:keywords>alpha, beta</cp:keywords>""" &
    """<dc:description>Line 1&#10;Line 2</dc:description>""" &
    """<cp:lastModifiedBy>Carol</cp:lastModifiedBy>""" &
    """<dcterms:created xsi:type="dcterms:W3CDTF">2020-01-02T03:04:05Z</dcterms:created>""" &
    """<dcterms:modified xsi:type="dcterms:W3CDTF">2021-06-07T08:09:10Z</dcterms:modified>""" &
    """<cp:category>Reports</cp:category><cp:contentStatus>Draft</cp:contentStatus>""" &
    """</cp:coreProperties>"""
  let expectedApp = """<?xml version="1.0" encoding="UTF-8" ?>""" &
    """<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">""" &
    """<Application>xl</Application><Manager>Dana</Manager>""" &
    """<Company>Example Ltd</Company></Properties>"""
  let expectedCustom = """<?xml version="1.0" encoding="UTF-8" ?>""" &
    """<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" """ &
    """xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">""" &
    """<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Reviewer">""" &
    """<vt:lpwstr>Alice &amp; Bob</vt:lpwstr></property>""" &
    """<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="Score">""" &
    """<vt:r8>4.5</vt:r8></property>""" &
    """<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="4" name="Approved">""" &
    """<vt:bool>true</vt:bool></property>""" &
    """<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="5" name="Due">""" &
    """<vt:date>2026-01-31T00:00:00Z</vt:date></property></Properties>"""
  doAssert sameXml(parseXmlString(expectedCore),
                   parseXmlString(partText(path, "docProps/core.xml")))
  doAssert sameXml(parseXmlString(expectedApp),
                   parseXmlString(partText(path, "docProps/app.xml")))
  doAssert sameXml(parseXmlString(expectedCustom),
                   parseXmlString(partText(path, "docProps/custom.xml")))
  doAssert partContentType(path, "docProps/custom.xml") ==
    "application/vnd.openxmlformats-officedocument.custom-properties+xml"

  let reader = openReader(path)
  doAssert reader.properties.title == props.title
  doAssert reader.properties.creator == props.creator
  doAssert reader.properties.application == "xl"
  doAssert reader.properties.company == "Example Ltd"
  doAssert reader.properties.custom.len == 4
  doAssert reader.properties.custom[2].kind == dpBoolean
  doAssert reader.properties.custom[3].kind == dpDate
  reader.close()
  removeFile(path)

  let defaultPath = tempPath("default-props.xlsx")
  var defaultWriter = openStreamingWriter(defaultPath, "Sheet1",
    XlsxWriteOptions(compression: false))
  defaultWriter.writeRow(1, @[numberCell(1)])
  defaultWriter.close()
  doAssert "<dc:creator>xlsx</dc:creator>" in
    partText(defaultPath, "docProps/core.xml")
  doAssert not hasPart(defaultPath, "docProps/custom.xml")
  removeFile(defaultPath)

proc testPropertyValidation() =
  let path = tempPath("bad-props.xlsx")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  var props = XlsxDocumentProperties()
  props.custom.add XlsxCustomProperty(name: "", text: "x", kind: dpText)
  var raised = false
  try:
    writer.setProperties(props)
  except CatchableError:
    raised = true
  doAssert raised
  # No dark "unknown" kind any more; an empty name is the validation error.
  props.custom[0].name = "valid"
  writer.setProperties(props)
  doAssert true
  writer.close()
  removeFile(path)

when isMainModule:
  let root = repoRoot()
  testLegacyPreservation(root)
  testTypedReading(root)
  testTypedWriting(root)
  testPropertyValidation()
  testChangedProperties(root)
  testOpcPreservation(root)
  echo "tests/unit/tdocprops.nim: OK"
