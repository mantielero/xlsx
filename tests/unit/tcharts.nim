## Unit tests for Phase 5.7 chart preservation and typed reading.
##
## A legacy cell edit must keep chart XML, drawing relationships and embedded
## workbook data byte for byte. The licensed `openpyxl/sample.xlsx` fixture has
## six line charts but no external data, so one chart relationship and its
## embedded part are synthesised at test time without adding a binary fixture.

import std/[os, strutils]
import ../../src/xlsx
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/opc
import ../../src/xlsx/xmlio/spandom
import ../../src/xlsx/zipio
import ../../src/xlsx/zipwriter
import ../../tools/xmlcmp

const
  ChartFixture = "tests/fixtures/openpyxl/sample.xlsx"
  SyntheticChartRelsXml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalData" Target="../embeddings/workbook1.xlsx"/></Relationships>"""
  SyntheticExternalTypeXml = """<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>"""
  SyntheticExternalBytes = "PK\x03\x04synthetic external workbook"

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string): string =
  getTempDir() / "xl-charts-" & name & ".xlsx"

proc partText(path, part: string): string =
  let zip = openZip(path)
  defer: zip.close()
  zip.readEntry(part)

proc childFragment(path, part, name: string): string =
  let doc = parseSpandom(partText(path, part))
  let node = doc.root.findChild(name)
  if node == nil: "" else: doc.serializeNode(node)

proc hasRelationshipSuffix(path, sourcePart, kind, target: string): bool =
  let pkg = openPackage(path)
  defer: pkg.close()
  for rel in pkg.relationships(sourcePart):
    if rel.mode == tmInternal and rel.kind.endsWith(kind) and
       rel.target.endsWith(target):
      return true

proc partContentType(path, part: string): string =
  let pkg = openPackage(path)
  defer: pkg.close()
  pkg.part(part).contentType

proc chartParts(): seq[string] =
  for i in 1 .. 6:
    result.add "xl/charts/chart" & $i & ".xml"

proc editAndSave(source, path: string) =
  var workbook = openWorkbook(source)
  workbook[1]["A1"] = "Changed"
  workbook.save(path)

proc testChartPreservation(root: string) =
  let source = root / ChartFixture
  var parts = @["xl/drawings/drawing1.xml",
                "xl/drawings/_rels/drawing1.xml.rels"]
  for part in chartParts():
    parts.add part
  var before: seq[string] = @[]
  for part in parts:
    before.add partText(source, part)
  let drawingBefore = childFragment(source, "xl/worksheets/sheet1.xml",
                                    "drawing")

  let path = tempPath("preservation")
  editAndSave(source, path)
  for i, part in parts:
    doAssert partText(path, part) == before[i], "changed part: " & part
  doAssert sameXml(parseXmlString(drawingBefore),
    parseXmlString(childFragment(path, "xl/worksheets/sheet1.xml", "drawing")))
  for part in chartParts():
    doAssert hasRelationshipSuffix(path, "xl/drawings/drawing1.xml", "/chart",
                                   part)
    doAssert partContentType(path, part) == partContentType(source, part)

  let reader = openReader(path)
  try:
    var changed = ""
    for row in reader.sheet(0).rows:
      if row.index == 0:
        changed = row.cell("A1").value
        break
    doAssert changed == "Changed"
    doAssert reader.sheet(0).images.len == 0
  finally:
    reader.close()
  removeFile(path)

proc makeSyntheticChartSource(root: string): string =
  ## Add one external-data relationship and embedded part to the licensed file.
  let source = root / ChartFixture
  result = tempPath("synthetic-source")
  let zip = openZip(source)
  defer: zip.close()
  var writer = openZipWriter(result)
  for entry in zip.entries:
    if entry.kind != zkFile: continue
    var content = zip.readEntry(entry.name)
    case entry.name
    of "[Content_Types].xml":
      doAssert content.find("</Types>") > 0
      content = content.replace("</Types>", SyntheticExternalTypeXml & "</Types>")
    of "xl/charts/chart1.xml":
      const marker = "</c:chartSpace>"
      doAssert content.find(marker) > 0
      content = content.replace(marker, "<c:externalData r:id=\"rId1\"/>" & marker)
    else: discard
    writer.addEntry(entry.name, content, stored = true)
  writer.addEntry("xl/charts/_rels/chart1.xml.rels", SyntheticChartRelsXml,
                  stored = true)
  writer.addEntry("xl/embeddings/workbook1.xlsx", SyntheticExternalBytes,
                  stored = true)
  writer.close()

proc testExternalDataPreservation(root: string) =
  let source = makeSyntheticChartSource(root)
  let parts = @["xl/charts/chart1.xml",
                "xl/charts/_rels/chart1.xml.rels",
                "xl/embeddings/workbook1.xlsx"]
  var before: seq[string] = @[]
  for part in parts:
    before.add partText(source, part)

  let path = tempPath("external-data")
  editAndSave(source, path)
  for i, part in parts:
    doAssert partText(path, part) == before[i], "changed part: " & part
  doAssert partText(path, "xl/charts/chart1.xml").contains(
    "<c:externalData r:id=\"rId1\"/>")
  doAssert hasRelationshipSuffix(path, "xl/charts/chart1.xml", "/externalData",
    "xl/embeddings/workbook1.xlsx")
  doAssert partContentType(path, "xl/embeddings/workbook1.xlsx") ==
    partContentType(source, "xl/embeddings/workbook1.xlsx")
  block:
    let w = openWorkbook(path)
    w.close()
  removeFile(source)
  removeFile(path)

proc expectReadError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxXmlFormatError"
  except XlsxXmlFormatError:
    discard

proc expectWriteError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxWriteError"
  except XlsxWriteError:
    discard

proc stripExtensionLists(xml: string): string =
  ## Remove vendor `<a:extLst>` blocks; creation ids are preserved, not authored.
  result = xml
  while true:
    let start = result.find("<a:extLst")
    if start < 0: break
    let finish = result.find("</a:extLst>", start)
    if finish < 0: break
    result = result[0 ..< start] & result[finish + "</a:extLst>".len .. ^1]

proc chartsFromFixture(path: string): seq[XlsxChart] =
  let reader = openReader(path)
  defer: reader.close()
  result = reader.sheet(0).charts

proc testLineChartWriter(root: string) =
  let source = root / ChartFixture
  let expectedCharts = chartsFromFixture(source)
  doAssert expectedCharts.len == 6
  let path = tempPath("written-line-charts")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setCharts(expectedCharts)
  writer.close()

  doAssert sameXml(
    parseXmlString(stripExtensionLists(partText(source, "xl/drawings/drawing1.xml"))),
    parseXmlString(partText(path, "xl/drawings/drawing1.xml")))
  for i in 1 .. 6:
    doAssert hasRelationshipSuffix(path, "xl/drawings/drawing1.xml", "/chart",
      "xl/charts/chart" & $i & ".xml")
    doAssert hasRelationshipSuffix(source, "xl/drawings/drawing1.xml", "/chart",
      "xl/charts/chart" & $i & ".xml")
  doAssert sameXml(
    parseXmlString(childFragment(source, "xl/worksheets/sheet1.xml", "drawing")),
    parseXmlString(childFragment(path, "xl/worksheets/sheet1.xml", "drawing")))
  for i in 1 .. 6:
    doAssert partContentType(path, "xl/charts/chart" & $i & ".xml") ==
      partContentType(source, "xl/charts/chart" & $i & ".xml")
  doAssert hasRelationshipSuffix(path, "xl/worksheets/sheet1.xml", "/drawing",
    "xl/drawings/drawing1.xml")
  for i in 1 .. 6:
    doAssert hasRelationshipSuffix(path, "xl/drawings/drawing1.xml", "/chart",
      "xl/charts/chart" & $i & ".xml")

  let written = chartsFromFixture(path)
  doAssert written.len == 6
  for i, chart in written:
    doAssert chart.chartType == xctLine
    doAssert chart.title == expectedCharts[i].title
    doAssert chart.series.len == expectedCharts[i].series.len
    doAssert chart.series[0].nameRef == expectedCharts[i].series[0].nameRef
    doAssert chart.series[0].categoryRef == expectedCharts[i].series[0].categoryRef
    doAssert chart.series[0].valueRef == expectedCharts[i].series[0].valueRef
    doAssert chart.anchor.kind == expectedCharts[i].anchor.kind
    doAssert chart.anchor.fromCol == expectedCharts[i].anchor.fromCol
    doAssert chart.anchor.fromRow == expectedCharts[i].anchor.fromRow
  removeFile(path)

proc testLineChartWriterValidation(root: string) =
  var chart = chartsFromFixture(root / ChartFixture)[0]
  let path = tempPath("written-chart-validation")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  expectWriteError(proc() = writer.setCharts(@[]))
  chart.series = @[]
  expectWriteError(proc() = writer.setCharts(@[chart]))
  chart = chartsFromFixture(root / ChartFixture)[0]
  chart.chartType = xctUnknown
  expectWriteError(proc() = writer.setCharts(@[chart]))
  chart = chartsFromFixture(root / ChartFixture)[0]
  chart.anchor.kind = xiakUnknown
  expectWriteError(proc() = writer.setCharts(@[chart]))
  writer.setCharts(@[chartsFromFixture(root / ChartFixture)[0]])
  expectWriteError(proc() = writer.setCharts(@[chart]))
  writer.close()
  removeFile(path)

proc testChartTypeRoundTrip(root: string) =
  let base = chartsFromFixture(root / ChartFixture)[0]
  let types = [xctBar, xctLine, xctPie, xctScatter]
  let elements = ["barChart", "lineChart", "pieChart", "scatterChart"]
  var charts: seq[XlsxChart] = @[]
  for i, kind in types:
    var chart = base
    chart.chartType = kind
    charts.add chart
  let path = tempPath("written-chart-types")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setCharts(charts)
  writer.close()
  for i, kind in types:
    let part = "xl/charts/chart" & $(i + 1) & ".xml"
    doAssert partText(path, part).contains("<c:" & elements[i])
  let written = chartsFromFixture(path)
  doAssert written.len == 4
  for i, kind in types:
    doAssert written[i].chartType == kind
    doAssert written[i].title == base.title
    doAssert written[i].series.len == base.series.len
    doAssert written[i].series[0].nameRef == base.series[0].nameRef
    doAssert written[i].series[0].categoryRef == base.series[0].categoryRef
    doAssert written[i].series[0].valueRef == base.series[0].valueRef
  removeFile(path)

proc relationshipIds(path, part: string): seq[string] =
  let pkg = openPackage(path)
  defer: pkg.close()
  for rel in pkg.relationships(part):
    result.add rel.id

proc testChartCoexistence(root: string) =
  let chart = chartsFromFixture(root / ChartFixture)[0]
  let zip = openZip(root / "tests/fixtures/libxlsxwriter/image04.xlsx")
  defer: zip.close()
  var image = XlsxImage(
    anchor: XlsxImageAnchor(kind: xiakOneCell, fromCol: 1, fromRow: 2,
                          fromColOffset: 0, fromRowOffset: 0),
    mediaType: "image/bmp", data: zip.readEntry("xl/media/image1.bmp"))
  let table = XlsxTable(id: 1, name: "Items", displayName: "Items",
    reference: "A1:B2", columns: @[XlsxTableColumn(id: 1, name: "A"),
                                   XlsxTableColumn(id: 2, name: "B")])
  let comment = XlsxComment(reference: "D1", author: "Reviewer", authorId: 0,
                          text: "Note")
  let path = tempPath("written-coexistence")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setCharts(@[chart])
  writer.setImages(@[image])
  writer.setTables(@[table])
  writer.setComments(@[comment])
  writer.close()

  let ids = relationshipIds(path, "xl/worksheets/sheet1.xml")
  doAssert ids.len == 4
  for i in 0 ..< ids.len:
    for j in i + 1 ..< ids.len:
      doAssert ids[i] != ids[j]
  doAssert childFragment(path, "xl/worksheets/sheet1.xml", "drawing").contains(
    "r:id=\"" & ids[0] & "\"")
  doAssert hasRelationshipSuffix(path, "xl/drawings/drawing1.xml", "/chart",
    "xl/charts/chart1.xml")
  doAssert hasRelationshipSuffix(path, "xl/drawings/drawing1.xml", "/image",
    "xl/media/image1.bmp")
  doAssert hasRelationshipSuffix(path, "xl/worksheets/sheet1.xml", "/table",
    "xl/tables/table1.xml")
  doAssert hasRelationshipSuffix(path, "xl/worksheets/sheet1.xml", "/comments",
    "xl/comments1.xml")

  let reader = openReader(path)
  defer: reader.close()
  doAssert reader.sheet(0).charts.len == 1
  doAssert reader.sheet(0).images.len == 1
  doAssert reader.sheet(0).tables.len == 1
  doAssert reader.sheet(0).comments.len == 1
  removeFile(path)

proc testTypedCharts(root: string) =
  let path = root / ChartFixture
  let reader = openReader(path)
  defer: reader.close()
  let sheet = reader.sheet(0)
  doAssert sheet.charts.len == 6
  doAssert sheet.images.len == 0
  for i, chart in sheet.charts:
    doAssert chart.chartType == xctLine
    doAssert chart.drawingPart == "xl/drawings/drawing1.xml"
    doAssert chart.chartPart == "xl/charts/chart" & $(i + 1) & ".xml"
    doAssert chart.id == i + 2
    doAssert chart.name == "Chart " & $(i + 1)
    doAssert chart.title.len > 0
    doAssert chart.series.len >= 1
    doAssert chart.series[0].nameRef.len > 0
    doAssert chart.series[0].categoryRef.contains("!")
    doAssert chart.series[0].valueRef.contains("!")
    doAssert chart.series[0].index == 0
    doAssert chart.series[0].order == 0
    doAssert chart.anchor.kind == xiakTwoCell
    doAssert chart.anchor.fromCol >= 9
    doAssert chart.anchor.fromRow >= 8
    doAssert chart.data.len == 0
    doAssert chart.rawXml.contains("<xdr:graphicFrame")
  doAssert sheet.charts[0].series.len == 2
  doAssert sheet.charts[0].series[1].index == 1
  doAssert sheet.charts[0].title == "Earnest vs. Reported"

proc testChartDataOption(root: string) =
  let path = root / ChartFixture
  let metadataOnly = openReader(path)
  defer: metadataOnly.close()
  doAssert metadataOnly.sheet(0).charts[0].data.len == 0
  let reader = openReader(path, XlsxReaderOptions(readChartData: true))
  defer: reader.close()
  let chart = reader.sheet(0).charts[0]
  doAssert chart.data == partText(path, chart.chartPart)
  doAssert chart.data.contains("<c:lineChart")
  doAssert chart.title == "Earnest vs. Reported"
  let noMetadata = openReader(path, XlsxReaderOptions(readSheetMetadata: false))
  defer: noMetadata.close()
  doAssert noMetadata.sheet(0).charts.len == 0

proc makeMalformedChartSource(root: string): string =
  ## Keep the drawing but replace one chart part with an invalid XML root.
  let source = root / ChartFixture
  result = tempPath("malformed-chart")
  let zip = openZip(source)
  defer: zip.close()
  var writer = openZipWriter(result)
  for entry in zip.entries:
    if entry.kind != zkFile: continue
    let content = (if entry.name == "xl/charts/chart1.xml":
                     "<notChart/>" else: zip.readEntry(entry.name))
    writer.addEntry(entry.name, content, stored = true)
  writer.close()

proc testMalformedChart(root: string) =
  let path = makeMalformedChartSource(root)
  expectReadError(proc() =
    let reader = openReader(path)
    defer: reader.close()
    discard reader.sheet(0).charts.len)
  removeFile(path)

proc makeChartOnlySource(root: string): string =
  ## Drop every picture from the drawing, leaving only graphic frames.
  let source = root / ChartFixture
  result = tempPath("chart-only")
  let zip = openZip(source)
  defer: zip.close()
  var writer = openZipWriter(result)
  for entry in zip.entries:
    if entry.kind != zkFile: continue
    var content = zip.readEntry(entry.name)
    if entry.name == "xl/drawings/drawing1.xml":
      content = content.replace("<xdr:pic>", "<xdr:notPic>")
                     .replace("</xdr:pic>", "</xdr:notPic>")
    writer.addEntry(entry.name, content, stored = true)
  writer.close()

proc testChartOnlyDrawing(root: string) =
  ## The fixture has no pictures; unknown drawing shapes must not create images.
  let path = makeChartOnlySource(root)
  let reader = openReader(path)
  defer: reader.close()
  doAssert reader.sheet(0).charts.len == 6
  doAssert reader.sheet(0).images.len == 0
  removeFile(path)

when isMainModule:
  let root = repoRoot()
  testChartPreservation(root)
  testExternalDataPreservation(root)
  testTypedCharts(root)
  testChartDataOption(root)
  testLineChartWriter(root)
  testChartTypeRoundTrip(root)
  testChartCoexistence(root)
  testLineChartWriterValidation(root)
  testMalformedChart(root)
  testChartOnlyDrawing(root)
  echo "tests/unit/tcharts.nim: OK"
