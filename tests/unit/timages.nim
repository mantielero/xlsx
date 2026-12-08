## Unit tests for Phase 5.6a–5.6e images.
##
## A legacy cell edit must keep drawing XML, drawing relationships and media
## bytes byte for byte. The worksheet `<drawing>` element, its relationships and
## content types are compared semantically because the legacy writer
## re-serialises those parts. Synthetic drawings cover anchor kinds and media
## headers absent from the licensed corpus without adding new binary fixtures.
## The streaming writer emits drawings, media and OPC metadata with XML parity
## against the licensed fixture and reads its own output back.

import std/[os, strutils]
import ../../src/xlsx
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/opc
import ../../src/xlsx/xmlio/spandom
import ../../src/xlsx/zipio
import ../../src/xlsx/zipwriter
import ../../tools/xmlcmp

const
  ImageFixture = "tests/fixtures/libxlsxwriter/image04.xlsx"
  EmptyDrawingFixture = "tests/fixtures/calamine/empty_sheet.xlsx"
  GraphicFrameFixture = "tests/fixtures/openpyxl/sample.xlsx"
  SyntheticContentTypesXml = """<Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="gif" ContentType="image/gif"/>"""
  SyntheticDrawingRelsXml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.bmp"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.png"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image3.jpeg"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image4.gif"/></Relationships>"""
  SyntheticDrawingXml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>304800</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>114300</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1" descr="red.bmp"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="2438400" y="1524000"/><a:ext cx="304800" cy="304800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor><xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="914400" cy="914400"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="Picture 2" descr="green.png"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="914400" cy="914400"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="4" name="Picture 3" descr="blue.jpeg"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId3"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:absoluteAnchor><xdr:absoluteAnchor><xdr:pos x="914400" y="0"/><xdr:ext cx="914400" cy="914400"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="5" name="Picture 4" descr="yellow.gif"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId4"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"""
  SyntheticPngBytes = "\x89PNG\r\n\x1a\nsynthetic-png"
  SyntheticJpegBytes = "\xff\xd8\xffsynthetic-jpeg"
  SyntheticGifBytes = "GIF89asynthetic-gif"

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string): string =
  getTempDir() / "xl-images-" & name & ".xlsx"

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

proc relationshipIds(path, sourcePart: string): seq[string] =
  let pkg = openPackage(path)
  defer: pkg.close()
  for rel in pkg.relationships(sourcePart):
    result.add rel.id

proc imagesFromFixture(path: string): seq[XlsxImage] =
  let reader = openReader(path, XlsxReaderOptions(readImageData: true))
  try:
    result = reader.sheet(0).images
  finally:
    reader.close()

proc preserveParts(root, fixture, name: string, parts: openArray[string],
                   drawingPart, drawingRelTarget: string) =
  let source = root / fixture
  var before: seq[string] = @[]
  for part in parts:
    before.add partText(source, part)
  let drawingBefore = childFragment(source, "xl/worksheets/sheet1.xml",
                                    "drawing")
  doAssert drawingBefore.len > 0

  let path = tempPath(name)
  var workbook = openWorkbook(source)
  workbook[1]["A1"] = "Changed"
  workbook.save(path)

  for i, part in parts:
    doAssert partText(path, part) == before[i], "changed part: " & part
  doAssert sameXml(parseXmlString(drawingBefore),
    parseXmlString(childFragment(path, "xl/worksheets/sheet1.xml", "drawing")))
  doAssert hasRelationshipSuffix(path, "xl/worksheets/sheet1.xml", "/drawing",
                                 drawingRelTarget)
  doAssert partContentType(path, drawingPart) ==
    partContentType(source, drawingPart)

  let reader = openReader(path)
  try:
    var changed = ""
    for row in reader.sheet(0).rows:
      if row.index == 0:
        changed = row.cell("A1").value
        break
    doAssert changed == "Changed"
  finally:
    reader.close()
  removeFile(path)

proc testBmpImagePreservation(root: string) =
  let parts = @["xl/drawings/drawing1.xml",
                "xl/drawings/_rels/drawing1.xml.rels",
                "xl/media/image1.bmp"]
  root.preserveParts(ImageFixture, "bmp", parts,
    "xl/drawings/drawing1.xml", "xl/drawings/drawing1.xml")
  let source = root / ImageFixture
  let path = tempPath("bmp-rels")
  var workbook = openWorkbook(source)
  workbook[1]["A1"] = "Changed"
  workbook.save(path)
  doAssert hasRelationshipSuffix(path, "xl/drawings/drawing1.xml", "/image",
                                 "xl/media/image1.bmp")
  doAssert partContentType(path, "xl/media/image1.bmp") ==
    partContentType(source, "xl/media/image1.bmp")
  removeFile(path)

proc testEmptyDrawingPreservation(root: string) =
  let parts = @["xl/drawings/drawing1.xml"]
  root.preserveParts(EmptyDrawingFixture, "empty", parts,
    "xl/drawings/drawing1.xml", "xl/drawings/drawing1.xml")

proc testTypedImages(root: string) =
  let path = root / ImageFixture
  let reader = openReader(path, XlsxReaderOptions(readImageData: true))
  try:
    let sheet = reader.sheet(0)
    doAssert sheet.images.len == 1
    let image = sheet.images[0]
    doAssert image.id == 2
    doAssert image.name == "Picture 1"
    doAssert image.description == "red.bmp"
    doAssert image.drawingPart == "xl/drawings/drawing1.xml"
    doAssert image.mediaPart == "xl/media/image1.bmp"
    doAssert image.mediaType == "image/bmp"
    doAssert image.data.startsWith("BM")
    doAssert image.anchor.kind == xiakTwoCell
    doAssert image.anchor.editAs == "oneCell"
    doAssert image.anchor.fromCol == 4
    doAssert image.anchor.fromRow == 8
    doAssert image.anchor.fromColOffset == 0
    doAssert image.anchor.fromRowOffset == 0
    doAssert image.anchor.toCol == 4
    doAssert image.anchor.toRow == 9
    doAssert image.anchor.toColOffset == 304800
    doAssert image.anchor.toRowOffset == 114300
    doAssert image.anchor.posX == -1
    doAssert image.anchor.posY == -1
    doAssert image.anchor.width == 304800
    doAssert image.anchor.height == 304800
    doAssert image.rawXml.contains("<xdr:twoCellAnchor")
  finally:
    reader.close()

proc testImageReaderOptions(root: string) =
  let path = root / ImageFixture
  let defaultReader = openReader(path)
  try:
    let image = defaultReader.sheet(0).images[0]
    doAssert image.data.len == 0
    doAssert image.mediaPart == "xl/media/image1.bmp"
  finally:
    defaultReader.close()

  let noMetadata = openReader(path,
    XlsxReaderOptions(readSheetMetadata: false, readImageData: true))
  try:
    doAssert noMetadata.sheet(0).images.len == 0
  finally:
    noMetadata.close()

proc testNonPictureDrawings(root: string) =
  let emptyReader = openReader(root / EmptyDrawingFixture)
  try:
    doAssert emptyReader.sheet(0).images.len == 0
  finally:
    emptyReader.close()
  let chartReader = openReader(root / GraphicFrameFixture)
  try:
    doAssert chartReader.sheet(0).images.len == 0
  finally:
    chartReader.close()

proc testMalformedDrawing(root: string) =
  let source = root / ImageFixture
  let path = tempPath("malformed-drawing")
  let pkg = openPackage(source)
  pkg.markDirty("xl/drawings/drawing1.xml", "<notDrawing/>")
  pkg.save(path)
  pkg.close()
  expectReadError(proc() =
    let reader = openReader(path)
    defer: reader.close()
    discard reader.sheet(0).images.len)
  removeFile(path)

proc makeSyntheticImageSource(root: string): string =
  ## Add synthetic anchors and media headers to the licensed BMP fixture.
  let source = root / ImageFixture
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
      content = content.replace("</Types>", SyntheticContentTypesXml & "</Types>")
    of "xl/drawings/drawing1.xml":
      content = SyntheticDrawingXml
    of "xl/drawings/_rels/drawing1.xml.rels":
      content = SyntheticDrawingRelsXml
    else: discard
    writer.addEntry(entry.name, content, stored = true)
  writer.addEntry("xl/media/image2.png", SyntheticPngBytes, stored = true)
  writer.addEntry("xl/media/image3.jpeg", SyntheticJpegBytes, stored = true)
  writer.addEntry("xl/media/image4.gif", SyntheticGifBytes, stored = true)
  writer.close()

proc testSyntheticAnchorPreservation(root: string) =
  let source = makeSyntheticImageSource(root)
  let parts = @["xl/drawings/drawing1.xml",
                "xl/drawings/_rels/drawing1.xml.rels",
                "xl/media/image1.bmp", "xl/media/image2.png",
                "xl/media/image3.jpeg", "xl/media/image4.gif"]
  var before: seq[string] = @[]
  for part in parts:
    before.add partText(source, part)

  let path = tempPath("synthetic")
  var workbook = openWorkbook(source)
  workbook[1]["A1"] = "Changed"
  workbook.save(path)

  for i, part in parts:
    doAssert partText(path, part) == before[i], "changed part: " & part
  for part in parts:
    if part.endsWith(".rels"): continue
    doAssert partContentType(path, part) == partContentType(source, part)
  for item in @[("png", "xl/media/image2.png"),
                 ("jpeg", "xl/media/image3.jpeg"),
                 ("gif", "xl/media/image4.gif")]:
    let extension = item[0]
    let part = item[1]
    doAssert hasRelationshipSuffix(path, "xl/drawings/drawing1.xml",
      "/image", part)
    doAssert partContentType(path, part).endsWith("/" & extension)

  let drawingXml = partText(path, "xl/drawings/drawing1.xml")
  doAssert drawingXml.contains("<xdr:twoCellAnchor")
  doAssert drawingXml.contains("<xdr:oneCellAnchor")
  doAssert drawingXml.contains("<xdr:absoluteAnchor")
  doAssert drawingXml.find("yellow.gif") > 0
  removeFile(path)
  removeFile(source)

proc testSyntheticImageReading(root: string) =
  let source = makeSyntheticImageSource(root)
  let reader = openReader(source, XlsxReaderOptions(readImageData: true))
  try:
    let images = reader.sheet(0).images
    doAssert images.len == 4
    doAssert images[0].anchor.kind == xiakTwoCell
    doAssert images[1].anchor.kind == xiakOneCell
    doAssert images[1].name == "Picture 2"
    doAssert images[1].anchor.fromCol == 0
    doAssert images[1].anchor.fromRow == 0
    doAssert images[1].anchor.posX == -1
    doAssert images[1].anchor.posY == -1
    doAssert images[1].anchor.width == 914400
    doAssert images[1].anchor.height == 914400
    doAssert images[2].anchor.kind == xiakAbsolute
    doAssert images[2].anchor.posX == 0
    doAssert images[2].anchor.posY == 0
    doAssert images[3].anchor.kind == xiakAbsolute
    doAssert images[3].name == "Picture 4"
    doAssert images[3].anchor.posX == 914400
    doAssert images[1].mediaType == "image/png"
    doAssert images[2].mediaType == "image/jpeg"
    doAssert images[3].mediaType == "image/gif"
    doAssert images[1].data == SyntheticPngBytes
    doAssert images[2].data == SyntheticJpegBytes
    doAssert images[3].data == SyntheticGifBytes
  finally:
    reader.close()
  removeFile(source)

proc testImageWriterParity(root: string) =
  let source = root / ImageFixture
  let expectedImages = imagesFromFixture(source)
  let path = tempPath("written-parity")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setImages(expectedImages)
  writer.close()

  doAssert sameXml(
    parseXmlString(partText(source, "xl/drawings/drawing1.xml")),
    parseXmlString(partText(path, "xl/drawings/drawing1.xml")))
  doAssert sameXml(
    parseXmlString(partText(source, "xl/drawings/_rels/drawing1.xml.rels")),
    parseXmlString(partText(path, "xl/drawings/_rels/drawing1.xml.rels")))
  doAssert sameXml(
    parseXmlString(childFragment(source, "xl/worksheets/sheet1.xml", "drawing")),
    parseXmlString(childFragment(path, "xl/worksheets/sheet1.xml", "drawing")))
  doAssert partText(path, "xl/media/image1.bmp") ==
    partText(source, "xl/media/image1.bmp")
  doAssert partContentType(path, "xl/media/image1.bmp") == "image/bmp"
  doAssert partContentType(path, "xl/drawings/drawing1.xml") ==
    partContentType(source, "xl/drawings/drawing1.xml")
  doAssert hasRelationshipSuffix(path, "xl/worksheets/sheet1.xml", "/drawing",
    "xl/drawings/drawing1.xml")
  doAssert hasRelationshipSuffix(path, "xl/drawings/drawing1.xml", "/image",
    "xl/media/image1.bmp")

  let written = imagesFromFixture(path)
  doAssert written.len == 1
  doAssert written[0].name == "Picture 1"
  doAssert written[0].description == "red.bmp"
  doAssert written[0].mediaPart == "xl/media/image1.bmp"
  doAssert written[0].data == expectedImages[0].data
  doAssert written[0].anchor.kind == xiakTwoCell
  doAssert written[0].anchor.width == 304800
  doAssert written[0].anchor.height == 304800
  removeFile(path)

proc testSyntheticImageWriterRoundTrip(root: string) =
  let source = makeSyntheticImageSource(root)
  let expectedImages = imagesFromFixture(source)
  let path = tempPath("written-synthetic")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setImages(expectedImages)
  writer.close()

  let written = imagesFromFixture(path)
  doAssert written.len == 4
  for i, image in written:
    doAssert image.anchor.kind == expectedImages[i].anchor.kind
    doAssert image.name == expectedImages[i].name
    doAssert image.description == expectedImages[i].description
    doAssert image.data == expectedImages[i].data
    doAssert image.anchor.width == expectedImages[i].anchor.width
    doAssert image.anchor.height == expectedImages[i].anchor.height
  doAssert written[0].anchor.kind == xiakTwoCell
  doAssert written[1].anchor.kind == xiakOneCell
  doAssert written[2].anchor.kind == xiakAbsolute
  doAssert written[3].anchor.kind == xiakAbsolute
  doAssert written[1].mediaPart == "xl/media/image2.png"
  doAssert written[2].mediaPart == "xl/media/image3.jpeg"
  doAssert written[3].mediaPart == "xl/media/image4.gif"
  for item in @[("png", "xl/media/image2.png"),
                 ("jpeg", "xl/media/image3.jpeg"),
                 ("gif", "xl/media/image4.gif")]:
    let extension = item[0]
    let part = item[1]
    doAssert hasRelationshipSuffix(path, "xl/drawings/drawing1.xml", "/image", part)
    doAssert partContentType(path, part).endsWith("/" & extension)
  let types = partText(path, "[Content_Types].xml")
  doAssert types.count("Extension=\"jpeg\"") == 1
  doAssert types.count("PartName=\"/xl/drawings/drawing1.xml\"") == 1
  removeFile(path)
  removeFile(source)

proc testImageWriterExtentFallback(root: string) =
  let zip = openZip(root / ImageFixture)
  defer: zip.close()
  let data = zip.readEntry("xl/media/image1.bmp")
  var image = XlsxImage(
    anchor: XlsxImageAnchor(kind: xiakOneCell, fromCol: 1, fromRow: 2,
                          fromColOffset: 0, fromRowOffset: 0),
    mediaType: "image/bmp", data: data)
  let path = tempPath("written-fallback")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setImages(@[image])
  writer.close()

  let written = imagesFromFixture(path)
  doAssert written.len == 1
  doAssert written[0].anchor.kind == xiakOneCell
  doAssert written[0].anchor.width == 304800
  doAssert written[0].anchor.height == 304800
  doAssert written[0].mediaPart == "xl/media/image1.bmp"
  doAssert written[0].name == "Picture 2"
  removeFile(path)

proc testImageWriterCoexistence(root: string) =
  let images = imagesFromFixture(root / ImageFixture)
  let table = XlsxTable(id: 1, name: "Items", displayName: "Items",
    reference: "A1:B2", columns: @[XlsxTableColumn(id: 1, name: "A"),
                                   XlsxTableColumn(id: 2, name: "B")])
  let comment = XlsxComment(reference: "D1", author: "Reviewer", authorId: 0,
                          text: "Note")
  let path = tempPath("written-coexistence")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setImages(images)
  writer.setTables(@[table])
  writer.setComments(@[comment])
  writer.close()

  let ids = relationshipIds(path, "xl/worksheets/sheet1.xml")
  doAssert ids.len == 4
  doAssert ids[0] != ids[1] and ids[0] != ids[2] and ids[0] != ids[3]
  doAssert ids[1] != ids[2] and ids[1] != ids[3] and ids[2] != ids[3]
  doAssert childFragment(path, "xl/worksheets/sheet1.xml", "drawing").contains(
    "r:id=\"" & ids[0] & "\"")
  doAssert hasRelationshipSuffix(path, "xl/worksheets/sheet1.xml", "/table",
    "xl/tables/table1.xml")
  doAssert hasRelationshipSuffix(path, "xl/worksheets/sheet1.xml", "/comments",
    "xl/comments1.xml")
  let sheet = partText(path, "xl/worksheets/sheet1.xml")
  doAssert sheet.find("<drawing ") < sheet.find("<legacyDrawing")
  doAssert sheet.find("<legacyDrawing") < sheet.find("<tableParts")

  let reader = openReader(path)
  try:
    let sheetData = reader.sheet(0)
    doAssert sheetData.images.len == 1
    doAssert sheetData.tables.len == 1
    doAssert sheetData.comments.len == 1
  finally:
    reader.close()
  removeFile(path)

proc testImageWriterValidation(root: string) =
  let images = imagesFromFixture(root / ImageFixture)
  let path = tempPath("written-validation")
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  try:
    expectWriteError(proc() = writer.setImages(@[]))
    var bad = images[0]
    bad.data = ""
    expectWriteError(proc() = writer.setImages(@[bad]))
    bad = images[0]
    bad.anchor.kind = xiakUnknown
    expectWriteError(proc() = writer.setImages(@[bad]))
    bad = images[0]
    bad.mediaPart = ""
    bad.mediaType = "text/plain"
    expectWriteError(proc() = writer.setImages(@[bad]))
    writer.setImages(images)
    expectWriteError(proc() = writer.setImages(images))
  finally:
    writer.close()
  removeFile(path)

proc testSheetCopyDropsDrawings(root: string) =
  let source = root / ImageFixture
  let drawingBefore = partText(source, "xl/drawings/drawing1.xml")
  let relsBefore = partText(source, "xl/drawings/_rels/drawing1.xml.rels")
  let mediaBefore = partText(source, "xl/media/image1.bmp")
  let drawingElementBefore = childFragment(source, "xl/worksheets/sheet1.xml",
                                           "drawing")

  var workbook = openWorkbook(source)
  let copied = workbook[1].copy("Image copy")
  doAssert copied.name == "Image copy"
  doAssert workbook.sheetCount == 2

  let path = tempPath("copy-drops-images")
  workbook.save(path)
  workbook.close()
  let zip = openZip(path)
  doAssert zip.hasEntry("xl/worksheets/sheet1.xml")
  doAssert zip.hasEntry("xl/worksheets/sheet2.xml")
  doAssert not zip.hasEntry("xl/worksheets/_rels/sheet2.xml.rels")
  doAssert partText(path, "xl/drawings/drawing1.xml") == drawingBefore
  doAssert partText(path, "xl/drawings/_rels/drawing1.xml.rels") == relsBefore
  doAssert partText(path, "xl/media/image1.bmp") == mediaBefore
  doAssert sameXml(parseXmlString(drawingElementBefore),
    parseXmlString(childFragment(path, "xl/worksheets/sheet1.xml", "drawing")))
  doAssert childFragment(path, "xl/worksheets/sheet2.xml", "drawing") == ""
  doAssert childFragment(path, "xl/worksheets/sheet2.xml", "legacyDrawing") == ""
  doAssert hasRelationshipSuffix(path, "xl/worksheets/sheet1.xml", "/drawing",
    "xl/drawings/drawing1.xml")
  doAssert partContentType(path, "xl/drawings/drawing1.xml") ==
    partContentType(source, "xl/drawings/drawing1.xml")

  let reader = openReader(path, XlsxReaderOptions(readImageData: true))
  try:
    doAssert reader.sheet(0).images.len == 1
    doAssert reader.sheet(1).images.len == 0
  finally:
    reader.close()
  block:
    let w = openWorkbook(path)
    w.close()
  zip.close()
  removeFile(path)

proc testSheetCopyDropsLegacyDrawings(root: string) =
  const CommentFixture = "tests/fixtures/openpyxl/comments.xlsx"
  let source = root / CommentFixture
  let commentsBefore = partText(source, "xl/comments1.xml")
  let vmlBefore = partText(source, "xl/drawings/vmlDrawing1.vml")
  let legacyElementBefore = childFragment(source, "xl/worksheets/sheet1.xml",
                                          "legacyDrawing")
  doAssert legacyElementBefore.len > 0

  var workbook = openWorkbook(source)
  discard workbook[1].copy("Notes copy")
  let path = tempPath("copy-drops-notes")
  workbook.save(path)
  workbook.close()

  doAssert partText(path, "xl/comments1.xml") == commentsBefore
  doAssert partText(path, "xl/drawings/vmlDrawing1.vml") == vmlBefore
  doAssert sameXml(parseXmlString(legacyElementBefore),
    parseXmlString(childFragment(path, "xl/worksheets/sheet1.xml",
                                 "legacyDrawing")))
  doAssert childFragment(path, "xl/worksheets/sheet2.xml", "legacyDrawing") == ""
  let zip = openZip(path)
  doAssert not zip.hasEntry("xl/worksheets/_rels/sheet2.xml.rels")
  block:
    let w = openWorkbook(path)
    w.close()
  zip.close()
  removeFile(path)

when isMainModule:
  let root = repoRoot()
  testBmpImagePreservation(root)
  testEmptyDrawingPreservation(root)
  testSyntheticAnchorPreservation(root)
  testTypedImages(root)
  testImageReaderOptions(root)
  testNonPictureDrawings(root)
  testMalformedDrawing(root)
  testSyntheticImageReading(root)
  testImageWriterParity(root)
  testSyntheticImageWriterRoundTrip(root)
  testImageWriterExtentFallback(root)
  testImageWriterCoexistence(root)
  testImageWriterValidation(root)
  testSheetCopyDropsDrawings(root)
  testSheetCopyDropsLegacyDrawings(root)
  echo "tests/unit/timages.nim: OK"
