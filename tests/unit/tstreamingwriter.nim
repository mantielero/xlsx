## Unit tests for the constant-memory streaming writer.

import std/[os, options, sequtils, strutils]
import ../../src/xlsx
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/zipwriter
import ../../tools/xmlcmp

proc requireContains(haystack, needle: string) =
  doAssert haystack.contains(needle), "missing: " & needle & "\n" & haystack

proc expectWriteError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxWriteError"
  except XlsxWriteError:
    discard

proc writeSample(path: string, mode: XlsxWriteStringMode, style: int): int =
  var writer = openStreamingWriter(path, "Data & Co",
                                   XlsxWriteOptions(stringMode: mode))
  let id = writer.registry.registerFormat(
    fontStyle(boldFont()))
  writer.writeRow(1, @[
    textCell("hello & <world>"),
    numberCell(42),
    boolCell(true),
    errorCell("#DIV/0!")])
  writer.beginRow(2)
  writer.writeCell(2, numberCell(6, style = id, formula = "2+4"))
  writer.endRow()
  writer.writeRow(3, @[textCell(" spaced ")])
  writer.writeRow(5, @[textCell("later")])
  writer.close()
  result = id

proc testStreamedZipEntry() =
  let path = getTempDir() / "xl-stream-entry.zip"
  let writer = openZipWriter(path)
  var entry = writer.beginEntry("chunks.txt")
  entry.writeChunk("abc")
  entry.writeChunk("")
  entry.writeChunk("def")
  entry.finishEntry()
  writer.close()
  let archive = openZip(path)
  doAssert archive.readEntry("chunks.txt") == "abcdef"
  var flags = 0'u16
  for entry in archive.entries:
    flags = entry.flags
  doAssert (flags and 0x0008'u16) != 0
  archive.close()
  removeFile(path)

proc testParts(mode: XlsxWriteStringMode) =
  let suffix = if mode == wsmInline: "inline" else: "shared"
  let path = getTempDir() / ("xl-streaming-writer-" & suffix & ".xlsx")
  let style = writeSample(path, mode, -1)
  doAssert style >= 1

  let archive = openZip(path)
  doAssert archive.hasEntry("[Content_Types].xml")
  doAssert archive.hasEntry("_rels/.rels")
  doAssert archive.hasEntry("xl/workbook.xml")
  doAssert archive.hasEntry("xl/_rels/workbook.xml.rels")
  doAssert archive.hasEntry("xl/worksheets/sheet1.xml")
  doAssert archive.hasEntry("xl/styles.xml")
  doAssert archive.hasEntry("docProps/core.xml")
  doAssert archive.hasEntry("docProps/app.xml")
  doAssert archive.hasEntry("xl/sharedStrings.xml") == (mode == wsmSharedTemp)

  let sheet = archive.readEntry("xl/worksheets/sheet1.xml")
  requireContains(sheet, "<row r=\"1\">")
  requireContains(sheet, "<row r=\"2\">")
  requireContains(sheet, "<row r=\"5\">")
  requireContains(sheet, "<f>2+4</f><v>6</v>")
  requireContains(sheet, "t=\"e\"")
  requireContains(sheet, "#DIV/0!")
  discard sameXml(parseXmlString(sheet), parseXmlString(sheet))
  if mode == wsmInline:
    requireContains(sheet, "t=\"inlineStr\"")
    requireContains(sheet, "hello &amp; &lt;world&gt;")
    requireContains(sheet, "<t xml:space=\"preserve\"> spaced </t>")
  else:
    requireContains(sheet, "t=\"s\"")
    let strings = archive.readEntry("xl/sharedStrings.xml")
    requireContains(strings, "count=\"3\" uniqueCount=\"3\"")
    requireContains(strings, "hello &amp; &lt;world&gt;")
    requireContains(strings, "<t xml:space=\"preserve\"> spaced </t>")
  let workbook = archive.readEntry("xl/workbook.xml")
  requireContains(workbook, "name=\"Data &amp; Co\"")
  let types = archive.readEntry("[Content_Types].xml")
  requireContains(types,
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")
  requireContains(types,
    "application/vnd.openxmlformats-officedocument.extended-properties+xml")
  archive.close()

  # The v2 editor and the streaming reader must both accept the file.
  let wb = openWorkbook(path)
  doAssert wb.sheetCount == 1
  wb.close()
  var reader = openReader(path)
  var rows: seq[string]
  for row in reader.sheet(0).rows:
    for i, cell in row.cells:
      if not cell.isEmpty:
        rows.add($row.number & ":" & $i & ":" & $cell.kind & ":" & cell.value)
  reader.close()
  doAssert rows.contains("1:0:" & $sctInlineStr & ":hello & <world>") or
           rows.contains("1:0:" & $sctSharedString & ":hello & <world>"),
    rows.join("; ")
  doAssert parseFloat(rows.filterIt(it.startsWith("1:1:"))[0].split(':')[^1]) == 42.0
  doAssert rows.contains("1:2:" & $sctBoolean & ":1"), rows.join("; ")
  doAssert rows.contains("1:3:" & $sctError & ":#DIV/0!"), rows.join("; ")
  doAssert parseFloat(rows.filterIt(it.startsWith("2:1:"))[0].split(':')[^1]) == 6.0
  doAssert rows.contains("3:0:" & $sctInlineStr & ": spaced ") or
           rows.contains("3:0:" & $sctSharedString & ": spaced "), rows.join("; ")
  doAssert rows.contains("5:0:" & $sctInlineStr & ":later") or
           rows.contains("5:0:" & $sctSharedString & ":later"), rows.join("; ")
  removeFile(path)

proc testFormulaAndStyle() =
  let path = getTempDir() / "xl-streaming-writer-style.xlsx"
  let style = writeSample(path, wsmInline, 0)
  var reader = openReader(path)
  var checked = false
  for row in reader.sheet(0).rows:
    for cell in row.cells:
      if cell.hasFormula:
        doAssert cell.formula == "2+4"
        doAssert cell.formulaType == sftNormal
        doAssert cell.style == style
        checked = true
  reader.close()
  doAssert checked
  removeFile(path)

proc testCompressionModes(compressed, shared: bool) =
  let mode = if shared: wsmSharedTemp else: wsmInline
  let name = (if compressed: "deflated" else: "stored") &
    (if shared: "-shared" else: "-inline") & ".xlsx"
  let path = getTempDir() / ("xl-streaming-writer-" & name)
  var writer = openStreamingWriter(path, "Compression", XlsxWriteOptions(
    stringMode: mode, compression: compressed,
    compressionBlockSize: 4096, compressionThreads: 3))
  for rowNumber in 1 .. 300:
    writer.writeRow(rowNumber, @[
      textCell("value-" & $rowNumber), numberCell(rowNumber)])
  writer.close()

  let archive = openZip(path)
  let sheetEntry = archive.entry("xl/worksheets/sheet1.xml")
  doAssert sheetEntry.compression ==
    (if compressed: zmDeflate else: zmStored)
  doAssert (sheetEntry.flags and 0x0008'u16) != 0
  let sheet = archive.readEntry("xl/worksheets/sheet1.xml")
  requireContains(sheet, "<row r=\"300\">")
  if shared:
    let stringsEntry = archive.entry("xl/sharedStrings.xml")
    doAssert stringsEntry.compression ==
      (if compressed: zmDeflate else: zmStored)
    requireContains(archive.readEntry("xl/sharedStrings.xml"), "value-300")
  archive.close()

  var reader = openReader(path)
  var rows, lastText: int
  for row in reader.sheet(0).rows:
    inc rows
    if row.number == 300:
      lastText = row.cells[0].value.len
      requireContains(row.cells[0].value, "value-300")
  reader.close()
  doAssert rows == 300
  doAssert lastText > 0
  removeFile(path)

proc testOrderErrors() =
  let path = getTempDir() / "xl-streaming-writer-errors.xlsx"
  var writer = openStreamingWriter(path)
  expectWriteError(proc() = writer.writeCell(1, numberCell(1)))
  writer.writeRow(1, @[numberCell(1)])
  expectWriteError(proc() = writer.writeRow(1, @[numberCell(2)]))
  writer.beginRow(2)
  expectWriteError(proc() = writer.beginRow(3))
  writer.writeCell(1, numberCell(1))
  expectWriteError(proc() = writer.writeCell(1, numberCell(2)))
  writer.endRow()
  expectWriteError(proc() = writer.writeCell(2, numberCell(3)))
  writer.close()
  removeFile(path)

testStreamedZipEntry()
testParts(wsmInline)
testParts(wsmSharedTemp)
testFormulaAndStyle()
testCompressionModes(true, false)
testCompressionModes(false, false)
testCompressionModes(true, true)
testCompressionModes(false, true)
testOrderErrors()
echo "tstreamingwriter: all streaming writer tests passed"
