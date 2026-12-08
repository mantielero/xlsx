## Unit tests for Excel limit validation in the streaming writer.

import std/[os, strutils]
import ../../src/xlsx
import ../../src/xlsx/zipwriter

proc expectWriteError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxWriteError"
  except XlsxWriteError:
    discard

proc testConstantsAndCoordinates() =
  doAssert MaxExcelRows == 1_048_576
  doAssert MaxExcelColumns == 16_384
  doAssert MaxExcelCellCharacters == 32_767
  doAssert MaxExcelSheetNameLength == 31

  validateExcelCoordinates(1, 1)
  validateExcelCoordinates(MaxExcelRows, MaxExcelColumns)
  expectWriteError(proc() = validateExcelRow(0))
  expectWriteError(proc() = validateExcelRow(MaxExcelRows + 1))
  expectWriteError(proc() = validateExcelColumn(0))
  expectWriteError(proc() = validateExcelColumn(MaxExcelColumns + 1))

proc testCellText() =
  validateCellText(repeat("a", MaxExcelCellCharacters))
  validateCellText(repeat("é", MaxExcelCellCharacters), "cell A1")
  expectWriteError(proc() = validateCellText(
    repeat("a", MaxExcelCellCharacters + 1)))
  expectWriteError(proc() = validateCellText(
    repeat("é", MaxExcelCellCharacters + 1), "cell A1"))

proc testSheetNames() =
  validateSheetName(repeat("a", MaxExcelSheetNameLength))
  validateSheetName(repeat("é", MaxExcelSheetNameLength))
  expectWriteError(proc() = validateSheetName(""))
  expectWriteError(proc() = validateSheetName(
    repeat("a", MaxExcelSheetNameLength + 1)))
  for c in ForbiddenSheetNameCharacters:
    expectWriteError(proc() = validateSheetName("Sheet" & c & "1"))

  validateSheetNames(@["Sales", "Costs", "details"])
  expectWriteError(proc() = validateSheetNames(@["Sales", "sales"]))
  expectWriteError(proc() = validateSheetNames(@["Á", "á"]))
  expectWriteError(proc() = validateSheetNames(@["Sales", "bad:name"]))

proc testWriterSheetName() =
  let invalid = getTempDir() / "xl-limits-invalid-name.xlsx"
  expectWriteError(proc() = discard openStreamingWriter(invalid, "bad:name"))
  doAssert not fileExists(invalid)

  let valid = getTempDir() / "xl-limits-valid-name.xlsx"
  let name = repeat("é", MaxExcelSheetNameLength)
  var writer = openStreamingWriter(valid, name)
  writer.writeRow(1, @[numberCell(1)])
  writer.close()
  let archive = openZip(valid)
  doAssert archive.readEntry("xl/workbook.xml").find(name) >= 0
  archive.close()
  removeFile(valid)

proc testWriterCellText(mode: XlsxWriteStringMode) =
  let suffix = if mode == wsmInline: "inline" else: "shared"
  let path = getTempDir() / ("xl-limits-cells-" & suffix & ".xlsx")
  var writer = openStreamingWriter(path, "Limits",
                                   XlsxWriteOptions(stringMode: mode))
  writer.beginRow(1)
  expectWriteError(proc() = writer.writeCell(1, textCell(
    repeat("x", MaxExcelCellCharacters + 1))))
  expectWriteError(proc() = writer.writeCell(1, errorCell(
    repeat("e", MaxExcelCellCharacters + 1))))
  writer.writeCell(1, textCell("ok"))
  writer.endRow()
  expectWriteError(proc() = writer.writeCell(1, numberCell(1)))
  expectWriteError(proc() = writer.writeRow(0, @[numberCell(1)]))
  expectWriteError(proc() = writer.writeRow(MaxExcelRows + 1,
                                            @[numberCell(1)]))
  writer.beginRow(2)
  expectWriteError(proc() = writer.writeCell(MaxExcelColumns + 1,
                                             numberCell(1)))
  writer.endRow()
  writer.close()

  let archive = openZip(path)
  let sheet = archive.readEntry("xl/worksheets/sheet1.xml")
  if mode == wsmInline:
    doAssert sheet.find("ok") >= 0
  else:
    doAssert archive.readEntry("xl/sharedStrings.xml").find("ok") >= 0
    doAssert sheet.find("t=\"s\"") >= 0
  archive.close()
  doAssert sheet.find(repeat("x", 64)) < 0
  doAssert sheet.find(repeat("e", 64)) < 0
  removeFile(path)

proc testBoundaryCoordinates() =
  let path = getTempDir() / "xl-limits-boundary.xlsx"
  var boundary = openStreamingWriter(path)
  boundary.beginRow(MaxExcelRows)
  boundary.writeCell(MaxExcelColumns, numberCell(1))
  boundary.endRow()
  boundary.close()
  let archive = openZip(path)
  let sheet = archive.readEntry("xl/worksheets/sheet1.xml")
  archive.close()
  doAssert sheet.find("r=\"XFD" & $MaxExcelRows & "\"") >= 0, sheet
  removeFile(path)

testConstantsAndCoordinates()
testCellText()
testSheetNames()
testWriterSheetName()
testWriterCellText(wsmInline)
testWriterCellText(wsmSharedTemp)
testBoundaryCoordinates()
echo "texcellimits: all Excel limit tests passed"
