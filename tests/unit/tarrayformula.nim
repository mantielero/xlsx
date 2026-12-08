## Unit tests for Phase 7.3a: legacy CSE array-formula writing.

import std/[os, strutils]
import ../../src/xlsx
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/zipio

proc readSheet(path: string): string =
  let archive = openZip(path)
  try:
    result = archive.readEntry("xl/worksheets/sheet1.xml")
  finally:
    archive.close()

proc removeIfExists(path: string) =
  if fileExists(path):
    removeFile(path)

proc expectWriteError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxWriteError"
  except XlsxWriteError:
    discard

block: # emits the array attributes on the top-left cell
  let path = getTempDir() / "xl-array-write2.xlsx"
  var writer = openStreamingWriter(path)
  writer.setDimension("A1:A3")
  writer.writeRow(1, @[
    arrayFormulaCell(0, "SUM(B1:C1*B2:C2)", "A1:A3")])
  writer.writeRow(2, @[numberCell(0)])
  writer.writeRow(3, @[numberCell(0)])
  writer.close()

  let xml = readSheet(path)
  doAssert "<f t=\"array\" ref=\"A1:A3\">SUM(B1:C1*B2:C2)</f>" in xml
  removeFile(path)

block: # emitted fragment matches the licensed fixture byte for byte
  let fixture = "tests/fixtures/rust_xlsxwriter/array_formula01.xlsx"
  let fixtureXml = readSheet(fixture)
  let path = getTempDir() / "xl-array-parity.xlsx"
  var writer = openStreamingWriter(path)
  writer.setDimension("A1:C3")
  writer.writeRow(1, @[
    arrayFormulaCell(0, "SUM(B1:C1*B2:C2)", "A1:A3"),
    numberCell(0), numberCell(0)])
  writer.writeRow(2, @[numberCell(0), numberCell(0), numberCell(0)])
  writer.writeRow(3, @[numberCell(0), numberCell(0), numberCell(0)])
  writer.close()
  let xml = readSheet(path)
  const fragment = "<f t=\"array\" ref=\"A1:A3\">SUM(B1:C1*B2:C2)</f>"
  doAssert fragment in fixtureXml
  doAssert fragment in xml
  removeFile(path)

block: # array formula round-trips through the reader
  let path = getTempDir() / "xl-array-write3.xlsx"
  var writer = openStreamingWriter(path)
  writer.writeRow(1, @[arrayFormulaCell(0, "SUM(B1:C1*B2:C2)", "A1:A3")])
  writer.writeRow(2, @[numberCell(0)])
  writer.writeRow(3, @[numberCell(0)])
  writer.close()

  var reader = openReader(path)
  try:
    var rows: seq[XlsxStreamRow] = @[]
    for row in reader.sheet(0).rows:
      rows.add row
    let cell = rows[0].cells[0]
    doAssert cell.formulaType == sftArray
    doAssert cell.formula == "SUM(B1:C1*B2:C2)"
    doAssert cell.formulaRef == "A1:A3"
    doAssert not rows[1].cells[0].hasFormula
  finally:
    reader.close()
  removeFile(path)

block: # text array formula keeps its cached string and t="str"
  let path = getTempDir() / "xl-array-text.xlsx"
  var writer = openStreamingWriter(path)
  writer.writeRow(1, @[textArrayFormulaCell("ok", "IF(1=1,\"ok\",\"no\")",
                                             "A1:A1")])
  writer.close()
  let xml = readSheet(path)
  doAssert "<f t=\"array\" ref=\"A1:A1\">" in xml
  doAssert "t=\"str\"" in xml
  removeFile(path)

block: # validation rejects malformed array metadata
  let path = getTempDir() / "xl-array-err.xlsx"

  expectWriteError(proc() =
    var writer = openStreamingWriter(path)
    writer.writeRow(1, @[arrayFormulaCell(0, "SUM(A2:A3)", "")])
    writer.close())
  removeIfExists(path)

  expectWriteError(proc() =
    var writer = openStreamingWriter(path)
    writer.writeRow(1, @[arrayFormulaCell(0, "", "A1:A3")])
    writer.close())
  removeIfExists(path)

  expectWriteError(proc() =
    var writer = openStreamingWriter(path)
    writer.writeRow(1, @[arrayFormulaCell(0, "SUM(A2:A3)", "not a range")])
    writer.close())
  removeIfExists(path)

  expectWriteError(proc() =
    var writer = openStreamingWriter(path)
    var cell = numberCell(0, formula = "A1")
    cell.arrayRef = "A1:A3"
    writer.writeRow(1, @[cell])
    writer.close())
  removeIfExists(path)

block: # edit preserves array attributes
  let path = getTempDir() / "xl-array-edit.xlsx"
  copyFile("tests/fixtures/rust_xlsxwriter/array_formula01.xlsx", path)
  let wb = openWorkbook(path)
  wb["Sheet1"]["C3"] = "99"
  wb.save(path)
  wb.close()
  let xml = readSheet(path)
  doAssert "<f t=\"array\" ref=\"A1:A3\">SUM(B1:C1*B2:C2)</f>" in xml
  removeFile(path)

block: # structural edit rewrites the array ref too
  let path = getTempDir() / "xl-array-shift.xlsx"
  copyFile("tests/fixtures/rust_xlsxwriter/array_formula01.xlsx", path)
  let wb = openWorkbook(path)
  let ws = wb["Sheet1"]
  ws.insertCols(1, 1)           # A1:A3 -> B1:B3
  wb.save(path)
  wb.close()
  let xml = readSheet(path)
  doAssert "ref=\"B1:B3\"" in xml
  doAssert "ref=\"A1:A3\"" notin xml
  removeFile(path)

echo "tarrayformula: ok"
