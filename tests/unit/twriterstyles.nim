## Unit tests for Phase 5.1d writer style integration.
##
## A streaming writer can reuse an open `XlsxStylesDocument`: imported style
## records keep their ids and raw XML, new formats are appended, and the theme
## part is copied into the generated package with its content type and
## relationship. The fixtures provide a normal workbook and one with 164 dxfs.

import std/[options, os, strutils]
import ../../src/xlsx/reader
import ../../src/xlsx/styles
import ../../src/xlsx/writer
import ../../src/xlsx/xmlio/spandom
import ../../src/xlsx/zipio
import ../../tools/xmlcmp

const
  Sample = "tests/fixtures/openpyxl/sample.xlsx"
  Conditional = "tests/fixtures/openpyxl/conditional_formatting.xlsx"

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string): string =
  getTempDir() / "xl-writerstyles-" & name & ".xlsx"

proc records(xml, container, record: string): seq[string] =
  let doc = parseSpandom(xml)
  let node = doc.root.findChild(container)
  if node == nil:
    return @[]
  for child in node.children:
    if child.localName == record:
      result.add doc.serializeNode(child)

proc elementXml(xml, name: string): string =
  let doc = parseSpandom(xml)
  let node = doc.root.findChild(name)
  if node == nil: "" else: doc.serializeNode(node)

proc testSample(root: string) =
  let document = openStylesDocument(root / Sample)
  defer: closeStyles(document)

  document.setThemeColors(@[(name: "accent1", rgb: "123456")])
  let originalStyles = document.serializeStyles()
  let originalFonts = records(originalStyles, "fonts", "font")
  let originalXfs = records(originalStyles, "cellXfs", "xf")
  let originalNamedXfs = elementXml(originalStyles, "cellStyleXfs")
  let originalCellStyles = elementXml(originalStyles, "cellStyles")
  let theme = document.themeXml()
  doAssert originalFonts.len > 0
  doAssert originalXfs.len > 0
  doAssert theme.contains("123456")

  let path = tempPath("sample")
  let added = fontStyle(Font(name: "Writer Imported", hasBold: true, bold: true))
  var writer = openStreamingWriter(path, "Imported",
    XlsxWriteOptions(stylesDocument: document, compression: false))
  let addedId = writer.registerStyle(added)
  doAssert addedId == originalXfs.len
  doAssert writer.registerStyle(added) == addedId
  writer.writeRow(1, @[
    textCell("existing", style = originalXfs.len - 1),
    textCell("added", style = addedId)])
  writer.close()

  block:
    let zip = openZip(path)
    let generated = zip.readEntry("xl/styles.xml")
    doAssert sameXml(parseXmlString(originalNamedXfs),
                     parseXmlString(elementXml(generated, "cellStyleXfs")))
    doAssert sameXml(parseXmlString(originalCellStyles),
                     parseXmlString(elementXml(generated, "cellStyles")))

    let fonts = records(generated, "fonts", "font")
    doAssert fonts.len == originalFonts.len + 1
    for i in 0 ..< originalFonts.len:
      doAssert fonts[i] == originalFonts[i], "font " & $i & " changed"

    let xfs = records(generated, "cellXfs", "xf")
    doAssert xfs.len == originalXfs.len + 1
    for i in 0 ..< originalXfs.len:
      doAssert xfs[i] == originalXfs[i], "cellXf " & $i & " changed"
    doAssert fonts[^1].contains("Writer Imported")
    doAssert xfs[addedId].contains("fontId=\"" & $originalFonts.len & "\"")

    doAssert zip.readEntry("xl/theme/theme1.xml") == theme
    let types = zip.readEntry("[Content_Types].xml")
    doAssert types.contains("/xl/theme/theme1.xml")
    doAssert types.contains("theme+xml")
    let rels = zip.readEntry("xl/_rels/workbook.xml.rels")
    doAssert rels.contains("/theme\" Target=\"theme/theme1.xml\"")
    zip.close()

  block:
    let reader = openReader(path)
    var styles: seq[int] = @[]
    for row in reader.sheet(0).rows:
      for cell in row.cells:
        styles.add cell.style
    reader.close()
    doAssert styles == @[originalXfs.len - 1, addedId]
  removeFile(path)

proc testConditionalFormats(root: string) =
  let document = openStylesDocument(root / Conditional)
  defer: closeStyles(document)
  let originalStyles = document.serializeStyles()
  let originalDxfs = records(originalStyles, "dxfs", "dxf")
  let originalNamedXfs = elementXml(originalStyles, "cellStyleXfs")
  let originalCellStyles = elementXml(originalStyles, "cellStyles")
  let theme = document.themeXml()
  doAssert originalDxfs.len == 164
  doAssert originalCellStyles.contains("xfId=\"12\"")

  let path = tempPath("conditional")
  var writer = openStreamingWriter(path, "Conditional",
    XlsxWriteOptions(stylesDocument: document, compression: false))
  writer.writeRow(1, @[numberCell(1)])
  writer.close()

  block:
    let zip = openZip(path)
    let generated = zip.readEntry("xl/styles.xml")
    let dxfs = elementXml(generated, "dxfs")
    doAssert sameXml(parseXmlString(elementXml(originalStyles, "dxfs")),
                     parseXmlString(dxfs))
    doAssert records(generated, "dxfs", "dxf") == originalDxfs
    doAssert sameXml(parseXmlString(originalNamedXfs),
                     parseXmlString(elementXml(generated, "cellStyleXfs")))
    doAssert sameXml(parseXmlString(originalCellStyles),
                     parseXmlString(elementXml(generated, "cellStyles")))
    doAssert zip.readEntry("xl/theme/theme1.xml") == theme
    zip.close()

  # The generated workbook remains readable with all differential formats.
  block:
    let reader = openReader(path)
    var count = 0
    for row in reader.sheet(0).rows:
      for cell in row.cells:
        if not cell.isEmpty:
          inc count
    reader.close()
    doAssert count == 1
  removeFile(path)

proc testFreshWriter() =
  let path = tempPath("fresh")
  var writer = openStreamingWriter(path, "Fresh",
    XlsxWriteOptions(compression: false))
  let id = writer.registerStyle(fontStyle(boldFont()))
  writer.writeRow(1, @[textCell("x", style = id)])
  writer.close()
  let zip = openZip(path)
  let styles = zip.readEntry("xl/styles.xml")
  doAssert styles.contains("applyFont=\"1\"")
  doAssert not styles.contains("<cellStyles")
  doAssert not zip.hasEntry("xl/theme/theme1.xml")
  zip.close()
  removeFile(path)

when isMainModule:
  let root = repoRoot()
  testSample(root)
  testConditionalFormats(root)
  testFreshWriter()
  echo "tests/unit/twriterstyles.nim: OK"
