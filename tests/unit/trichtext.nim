## Unit tests for Phase 5.1c rich strings.
##
## The parser is checked at chunk boundaries and on namespaced input. Real
## fixtures exercise shared strings in all three reader modes and inline runs
## with explicit false font flags. The writer test round-trips both string
## modes and verifies the emitted OOXML.

import std/[options, os, strutils]
import ../../src/xlsx/reader
import ../../src/xlsx/richtext
import ../../src/xlsx/writer
import ../../src/xlsx/xmlio/tokenizer
import ../../src/xlsx/zipio

const
  RichSi = """<si><r><rPr><b/><i val="0"/><sz val="11"/><color rgb="FFFF0000"/><rFont val="Arial"/><family val="2"/><u val="double"/><scheme val="minor"/></rPr><t>one &amp; </t></r><r><t xml:space="preserve"> two</t></r><rPh sb="0" eb="3"><t>PHONETIC</t></rPh></si>"""
  SharedFixture = "tests/fixtures/calamine/rich_text_shared_strings.xlsx"
  InlineFixture = "tests/fixtures/closedxml/inlined_richtext.xlsx"
  PrefixedFixture = "tests/fixtures/calamine/richtext-namespaced.xlsx"

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string): string =
  getTempDir() / "xl-richtext-" & name & ".xlsx"

proc collect(xml: string, chunkSize: int): tuple[text: string, runs: RichTexts] =
  var
    tokenizer = newXmlTokenizer()
    state = newRichTextState()
    pos = 0
  while pos < xml.len:
    let count = min(chunkSize, xml.len - pos)
    tokenizer.addChunk(xml.toOpenArrayByte(pos, pos + count - 1),
                       final = pos + count == xml.len)
    pos += count
    tokenizer.collectRichText(state, result.text)
  result.runs = state.runs

proc testParser() =
  let parsed = collect(RichSi, 1)
  doAssert parsed.text == "one &  two", parsed.text
  doAssert parsed.runs.len == 2
  doAssert parsed.runs[0].text == "one & "
  doAssert parsed.runs[0].font.hasBold and parsed.runs[0].font.bold
  doAssert parsed.runs[0].font.hasItalic and not parsed.runs[0].font.italic
  doAssert parsed.runs[0].font.size == 11.0
  doAssert parsed.runs[0].font.family == 2
  doAssert parsed.runs[0].font.name == "Arial"
  doAssert parsed.runs[0].font.underline == ulDouble
  doAssert parsed.runs[0].font.scheme == fsMinor
  doAssert parsed.runs[0].font.color.rgb == "FFFF0000"
  doAssert parsed.runs[1].text == " two"
  doAssert parsed.runs[1].font == default(Font)
  doAssert richTextValue(parsed.runs) == parsed.text

  for chunkSize in [7, 64, 4096]:
    let other = collect(RichSi, chunkSize)
    doAssert other.text == parsed.text
    doAssert other.runs == parsed.runs

  let prefixed = collect("""<x:si xmlns:x="http://purl.oclc.org/ooxml/spreadsheetml/main"><x:r><x:rPr><x:b val="1"/><x:rFont val="Calibri"/></x:rPr><x:t>strict</x:t></x:r></x:si>""", 3)
  doAssert prefixed.text == "strict"
  doAssert prefixed.runs[0].font.hasBold and prefixed.runs[0].font.bold
  doAssert prefixed.runs[0].font.name == "Calibri"

  let bom = collect("\xEF\xBB\xBF<si><t>bom</t></si>", 2)
  doAssert bom.text == "bom"
  doAssert bom.runs.len == 0

proc firstCellOf(reader: XlsxReader, reference: string): XlsxStreamCell =
  for row in reader.sheet(0).rows:
    for cell in row.cells:
      if cell.reference == reference:
        return cell
  raise newException(ValueError, "missing cell " & reference)

proc sharedRuns(path: string, mode: XlsxSharedStringMode): RichTexts =
  let reader = openReader(path, XlsxReaderOptions(sharedStrings: mode))
  defer: reader.close()
  result = reader.sharedStringRiches(1)
  doAssert reader.hasSharedStringRuns(1)
  doAssert not reader.hasSharedStringRuns(0)
  doAssert firstCellOf(reader, "A2").riches == result

proc testSharedReader(root: string) =
  var expected: RichTexts
  for mode in [ssmMemory, ssmLazy, ssmMmap]:
    let runs = sharedRuns(root / SharedFixture, mode)
    if expected.len == 0:
      expected = runs
    else:
      doAssert runs == expected
  doAssert expected.len == 3
  doAssert expected[0].text == "test2"
  doAssert expected[1].text == " o"
  doAssert expected[2].text == "ther"
  doAssert expected[0].font.hasBold and expected[0].font.bold
  doAssert expected[0].font.name == "Calibri"
  doAssert expected[0].font.size == 11.0
  doAssert expected[0].font.color.theme == 1
  doAssert not expected[1].font.hasBold
  doAssert richTextValue(expected) == "test2 other"

  let reader = openReader(root / SharedFixture)
  defer: reader.close()
  let third = reader.sharedStringRiches(2)
  doAssert third.len == 3
  doAssert third[0].font.color.rgb == "FF00B050"
  doAssert third[2].font.color.rgb == "FF0070C0"
  doAssert firstCellOf(reader, "A1").riches.len == 0
  doAssert firstCellOf(reader, "A4").riches.len == 0

proc testInlineReader(root: string) =
  let reader = openReader(root / InlineFixture)
  defer: reader.close()
  let cell = firstCellOf(reader, "A1")
  doAssert cell.kind == sctInlineStr
  doAssert cell.riches.len == 4
  doAssert richTextValue(cell.riches) == cell.value
  doAssert cell.riches[0].text == "Year"
  doAssert cell.riches[0].font.hasBold and cell.riches[0].font.bold
  doAssert cell.riches[1].font.hasBold and not cell.riches[1].font.bold
  doAssert cell.riches[2].font.color.rgb == "FFFF0000"
  doAssert cell.riches[3].font.underline == ulNone
  doAssert firstCellOf(reader, "B1").riches.len == 0

  let prefixed = openReader(root / PrefixedFixture)
  defer: prefixed.close()
  doAssert firstCellOf(prefixed, "A1").value.contains("inline string")
  doAssert firstCellOf(prefixed, "H1").value.contains("shared string")

proc writeRich(path: string, mode: XlsxWriteStringMode,
               runs: RichTexts, formula = "") =
  var w = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(stringMode: mode, compression: false))
  try:
    w.writeRow(1, @[richTextCell(runs, formula = formula)])
  finally:
    # Release the ZIP file even when validation rejects a cell; Windows does
    # not allow removing an open file.
    w.close()

proc partText(path, part: string): string =
  let zip = openZip(path)
  defer: zip.close()
  result = zip.readEntry(part)

proc testWriter(root: string) =
  let runs: RichTexts = @[
    (text: "bold ", font: Font(hasBold: true, bold: true, name: "Arial")),
    (text: "&<plain", font: Font(color: initColor("FFFF0000")))]
  let inline = tempPath("inline")
  writeRich(inline, wsmInline, runs)
  let sheet = partText(inline, "xl/worksheets/sheet1.xml")
  doAssert sheet.contains("<is><r><rPr><rFont val=\"Arial\"/><b/></rPr>" &
                          "<t xml:space=\"preserve\">bold </t></r>")
  doAssert sheet.contains("<t>&amp;&lt;plain</t>")
  doAssert not sheet.contains("sharedStrings")
  let inlineReader = openReader(inline)
  defer:
    inlineReader.close()
    removeFile(inline)
  let inlineCell = firstCellOf(inlineReader, "A1")
  doAssert inlineCell.value == "bold &<plain"
  doAssert inlineCell.riches == runs

  let shared = tempPath("shared")
  writeRich(shared, wsmSharedTemp, runs)
  let strings = partText(shared, "xl/sharedStrings.xml")
  doAssert strings.contains("<si><r><rPr><rFont val=\"Arial\"/><b/></rPr>")
  doAssert strings.contains("uniqueCount=\"1\"")
  let sharedReader = openReader(shared)
  defer:
    sharedReader.close()
    removeFile(shared)
  doAssert firstCellOf(sharedReader, "A1").riches == runs
  doAssert sharedReader.sharedStringRiches(0) == runs

  let formulaPath = tempPath("formula")
  writeRich(formulaPath, wsmInline, runs, "1+1")
  let formulaSheet = partText(formulaPath, "xl/worksheets/sheet1.xml")
  doAssert formulaSheet.contains("t=\"str\"")
  doAssert formulaSheet.contains("<f>1+1</f><v>bold &amp;&lt;plain</v>")
  let formulaReader = openReader(formulaPath)
  defer:
    formulaReader.close()
    removeFile(formulaPath)
  let formulaCell = firstCellOf(formulaReader, "A1")
  doAssert formulaCell.formula == "1+1"
  doAssert formulaCell.value == "bold &<plain"
  doAssert formulaCell.riches.len == 0

  let invalid = tempPath("invalid")
  let huge: RichTexts = @[(text: repeat("x", 32_768), font: Font())]
  var failed = false
  try:
    writeRich(invalid, wsmInline, huge)
  except XlsxWriteError:
    failed = true
  doAssert failed, "long rich text must be rejected"
  if fileExists(invalid):
    removeFile(invalid)

when isMainModule:
  let root = repoRoot()
  testParser()
  testSharedReader(root)
  testInlineReader(root)
  testWriter(root)
  echo "tests/unit/trichtext.nim: OK"
