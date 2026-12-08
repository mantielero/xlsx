## Unit tests for Phase 4.2 font-free autofit.

import std/[os, strutils]
import ../../src/xlsx
import ../../src/xlsx/zipio

proc tempPath(name: string): string =
  getTempDir() / "xl-autofit-" & name & ".xlsx"

proc expectAutofitError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxAutofitError"
  except XlsxAutofitError:
    discard

proc expectWriteError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxWriteError"
  except XlsxWriteError:
    discard

proc testEmbeddedMetrics() =
  doAssert textPixelWidth("0000") == 28
  doAssert textPixelWidth("0000", afArial11) == 32
  doAssert textPixelWidth("iiii") == 12
  doAssert textPixelWidth("中") == 14
  doAssert textPixelWidth("中", afArial11) == 16
  doAssert textPixelWidth("\xF0\x9F\x98\x80") == 7
  doAssert textPixelWidth("\xFF") == 7
  doAssert textPixelWidth("a\nb") == textPixelWidth("ab")

proc testSpecFormula() =
  let raw = XlsxAutofitOptions(minWidth: 0.0)
  doAssert columnWidthFromPixels(56, raw) == 8.7109375
  doAssert columnWidthFromPixels(0, raw) == 0.7109375
  let defaults = defaultAutofitOptions()
  doAssert columnWidthFromPixels(0, defaults) == 8.43
  doAssert columnWidthFromPixels(100000, defaults) == 255.0

proc testLineCounts() =
  doAssert textLineCount("") == 1
  doAssert textLineCount("one\ntwo") == 2
  doAssert textLineCount("one\r\ntwo\rthree") == 3

proc testComputedDimensions() =
  let raw = XlsxAutofitOptions(minWidth: 0.0)
  let widths = autoFitColumnWidths(
    @["Header"],
    @[@[textCell("hello"), numberCell(12345678)], @[textCell("x")]], raw)
  doAssert widths.len == 2
  doAssert widths[1] > widths[0], "eight digits must be wider than hello"
  let heights = autoFitRowHeights(
    @[@[textCell("first\nsecond")], @[textCell("one")]])
  doAssert heights == @[30.0, 15.0]

proc testWriterIntegration() =
  let path = tempPath("writer")
  var writer = openStreamingWriter(
    path, options = XlsxWriteOptions(compression: false))
  writer.setColumnWidths(@[12.5, 12.5, 20.0])
  writer.writeRow(1, @[textCell("A"), textCell("B")], 30.0)
  writer.writeRow(2, @[numberCell(1), numberCell(2)])
  writer.close()
  let xml = openZip(path).readEntry("xl/worksheets/sheet1.xml")
  doAssert xml.contains("<cols>"), "missing cols element: " & xml
  doAssert xml.contains("width=\"12.5\" customWidth=\"1\"/>")
  doAssert xml.contains("<col min=\"1\" max=\"2\""), "equal widths must be grouped"
  doAssert xml.contains("<col min=\"3\" max=\"3\" width=\"20.0\" customWidth=\"1\"/>")
  doAssert xml.contains("<row r=\"1\" ht=\"30.0\" customHeight=\"1\">")
  doAssert xml.contains("<row r=\"2\">")
  removeFile(path)

proc testTypemapIntegration() =
  type Person = object
    name: string
    note: string

  let people = @[Person(name: "Ada", note: "first\nsecond")]
  let data = toSheet(people)
  let path = tempPath("typemap")
  var writer = openStreamingWriter(
    path, options = XlsxWriteOptions(compression: false))
  writer.writeSheet(data, 1, XlsxAutoFitOptions(enabled: true))
  writer.close()
  let xml = openZip(path).readEntry("xl/worksheets/sheet1.xml")
  doAssert xml.contains("<cols>"), "typemap autofit must emit column widths"
  doAssert xml.contains("<row r=\"2\" ht=\"30.0\" customHeight=\"1\">"),
    "typemap autofit must emit fitted row heights: " & xml
  removeFile(path)

proc testValidation() =
  expectAutofitError(proc() =
    discard columnWidthFromPixels(0, XlsxAutofitOptions(minWidth: -1.0)))
  expectAutofitError(proc() =
    discard columnWidthFromPixels(0, XlsxAutofitOptions(maxWidth: 256.0)))
  expectAutofitError(proc() =
    discard autoFitRowHeights(@[], XlsxAutofitOptions(rowHeight: 0.0)))
  let path = tempPath("invalid")
  var writer = openStreamingWriter(
    path, options = XlsxWriteOptions(compression: false))
  writer.writeRow(1, @[textCell("A")])
  expectWriteError(proc() = writer.setColumnWidths(@[10.0]))
  expectWriteError(proc() = writer.writeRow(2, @[textCell("B")], 500.0))
  writer.close()
  removeFile(path)

when isMainModule:
  testEmbeddedMetrics()
  testSpecFormula()
  testLineCounts()
  testComputedDimensions()
  testWriterIntegration()
  testTypemapIntegration()
  testValidation()
  echo "tests/unit/tautofit.nim: OK"
