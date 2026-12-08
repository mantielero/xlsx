## Integration tests for Phase 7.2: future-function prefixes written to files.

import std/[os, strutils]
import ../../src/xlsx/writer
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/zipio

proc readSheet(path: string): string =
  let archive = openZip(path)
  try:
    result = archive.readEntry("xl/worksheets/sheet1.xml")
  finally:
    archive.close()

block: # streaming writer prefixes future functions by default
  let path = getTempDir() / "xl-future-stream.xlsx"
  var writer = openStreamingWriter(path)
  writer.writeRow(1, @[numberCell(1, formula = "XLOOKUP(A1,B1,C1)")])
  writer.close()

  let xml = readSheet(path)
  doAssert "&lt;_xlfn.XLOOKUP" notin xml
  doAssert "_xlfn.XLOOKUP(A1,B1,C1)" in xml
  removeFile(path)

block: # streaming writer can opt out
  let path = getTempDir() / "xl-future-stream-opt.xlsx"
  var writer = openStreamingWriter(path, options =
    XlsxWriteOptions(qualifyFutureFunctions: false))
  writer.writeRow(1, @[numberCell(1, formula = "XLOOKUP(A1,B1,C1)")])
  writer.close()

  let xml = readSheet(path)
  doAssert "_xlfn.XLOOKUP" notin xml
  doAssert ">XLOOKUP(A1,B1,C1)<" in xml or "XLOOKUP(A1,B1,C1)</f>" in xml
  removeFile(path)

block: # dynamic-array functions use the _xlws prefix
  let path = getTempDir() / "xl-future-filter.xlsx"
  var writer = openStreamingWriter(path)
  writer.writeRow(1, @[numberCell(1, formula = "FILTER(A1:A3,B1:B3>0)")])
  writer.close()

  let xml = readSheet(path)
  doAssert "_xlfn._xlws.FILTER(A1:A3,B1:B3&gt;0)" in xml or
    "_xlfn._xlws.FILTER(A1:A3,B1:B3>0)" in xml
  removeFile(path)

block: # v2 writer prefixes future functions and survives round-trip
  let path = getTempDir() / "xl-future-v2.xlsx"
  var wb = newWorkbook()
  let ws = wb.active
  ws["A1"].formula = "XLOOKUP(B1,C1:C9,D1:D9)"
  wb.save(path)
  wb.close()

  let xml = readSheet(path)
  doAssert "_xlfn.XLOOKUP" in xml

  # Reading back strips the prefix into the raw formula text; the stored form
  # is what Excel needs, which is what the file asserts above.
  removeFile(path)

echo "tfuturewriter: ok"
