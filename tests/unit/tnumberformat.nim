## Tests for shortest round-trip floats and exact integer writing.

import std/[math, os, strutils]
import ../../src/xlsx
import ../../src/xlsx/private/fastfloat
import ../../src/xlsx/writer/numbers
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

proc bits(value: float64): uint64 = cast[uint64](value)

proc testFormatting() =
  var text = ""
  for value in [0'i64, 1, -1, 42, -42, high(int64), low(int64)]:
    text.setLen(0)
    appendInteger(text, value)
    doAssert text == $value, "got " & text & ", expected " & $value
  text.setLen(0)
  appendNumber(text, 0.1)
  doAssert text == "0.1"

  # Canonical forms are pinned explicitly: `$float` changes its notation
  # between supported Nim versions, while addFloatRoundtrip does not.
  for item in [("0.0", 0.0), ("-0.0", -0.0), ("1.0", 1.0), ("42.0", 42.0),
               ("0.1", 0.1), ("0.3", 0.3), ("1e+20", 1e20),
               ("0.0000001", 1e-7), ("5e-324", 5e-324),
               ("1.7976931348623157e+308", 1.7976931348623157e308),
               ("9007199254740992.0", 9007199254740992.0),
               ("123456789.12345679", 123456789.123456789)]:
    let formatted = formatNumber(item[1])
    doAssert formatted == item[0],
      "got " & formatted & ", expected " & item[0]
    doAssert bits(parseFloatFast(formatted)) == bits(item[1]),
      "round-trip failed for " & formatted

  doAssert not exceedsExactInteger(9007199254740992'i64)
  doAssert exceedsExactInteger(9007199254740993'i64)
  doAssert exceedsExactInteger(-9007199254740993'i64)
  doAssert not exceedsExactInteger("9007199254740992")
  doAssert exceedsExactInteger("9007199254740993")
  doAssert exceedsExactInteger("-9007199254740993")
  doAssert not exceedsExactInteger("00009007199254740992")

  for value in [Inf, -Inf, NaN]:
    let current = value
    text.setLen(0)
    expectWriteError(proc() = appendNumber(text, current))
  echo "tnumberformat: lexical formatting and exactness checks passed"

proc testCellTypes() =
  let small = numberCell(42)
  doAssert small.kind == wckNumber
  doAssert small.hasInteger
  doAssert small.integer == 42
  doAssert small.integerText == ""
  let fraction = numberCell(3.14)
  doAssert fraction.kind == wckNumber
  doAssert not fraction.hasInteger
  doAssert fraction.number == 3.14
  let unsigned = numberCell(high(uint64))
  doAssert unsigned.kind == wckNumber
  doAssert unsigned.hasInteger
  doAssert unsigned.integerText == $high(uint64)
  echo "tnumberformat: numeric cell constructors preserve exact integers"

proc writeDataset(path: string, options: XlsxWriteOptions) =
  var writer = openStreamingWriter(path, "Numbers", options)
  writer.writeRow(1, @[
    numberCell(42),
    numberCell(-7'i64),
    numberCell(0.1),
    numberCell(9007199254740993'i64),
    numberCell(high(uint64)),
    numberCell(low(int64)),
    numberCell(1.2345678901234567e20)])
  writer.close()

proc readValues(path: string): seq[(int, XlsxStreamCellType, string)] =
  var reader = openReader(path)
  for row in reader.sheet(0).rows:
    for cell in row.cells:
      if cell.kind != sctEmpty:
        result.add((cell.col, cell.kind, cell.value))
  reader.close()

proc testNumericCells() =
  let path = getTempDir() / "xl-numbers-numeric.xlsx"
  writeDataset(path, defaultWriteOptions())
  let archive = openZip(path)
  let sheet = archive.readEntry("xl/worksheets/sheet1.xml")
  requireContains(sheet, "<v>42</v>")
  requireContains(sheet, "<v>-7</v>")
  requireContains(sheet, "<v>0.1</v>")
  requireContains(sheet, "<v>9007199254740993</v>")
  requireContains(sheet, "<v>18446744073709551615</v>")
  requireContains(sheet, "<v>-9223372036854775808</v>")
  requireContains(sheet, "<v>" & formatNumber(1.2345678901234567e20) & "</v>")
  doAssert not sheet.contains("t=\"inlineStr\"")
  discard sameXml(parseXmlString(sheet), parseXmlString(sheet))
  archive.close()

  let values = readValues(path)
  doAssert values.len == 7
  doAssert values[0] == (0, sctNumber, "42")
  doAssert values[1] == (1, sctNumber, "-7")
  doAssert values[2] == (2, sctNumber, "0.1")
  doAssert parseFloat(values[3][2]) == 9007199254740992.0
  removeFile(path)
  echo "tnumberformat: numeric cells use exact shortest lexical forms"

proc testLargeIntegersAsInlineStrings() =
  let path = getTempDir() / "xl-numbers-inline.xlsx"
  writeDataset(path, XlsxWriteOptions(largeIntegersAsText: true))
  let archive = openZip(path)
  let sheet = archive.readEntry("xl/worksheets/sheet1.xml")
  requireContains(sheet, "<v>42</v>")
  requireContains(sheet, "<v>-7</v>")
  requireContains(sheet, "<is><t>9007199254740993</t></is>")
  requireContains(sheet, "<is><t>18446744073709551615</t></is>")
  requireContains(sheet, "<is><t>-9223372036854775808</t></is>")
  doAssert not sheet.contains("<v>9007199254740993</v>")
  doAssert not archive.hasEntry("xl/sharedStrings.xml")
  archive.close()

  let values = readValues(path)
  doAssert values[0] == (0, sctNumber, "42")
  doAssert values[3] == (3, sctInlineStr, "9007199254740993")
  doAssert values[4] == (4, sctInlineStr, "18446744073709551615")
  doAssert values[5] == (5, sctInlineStr, "-9223372036854775808")
  removeFile(path)
  echo "tnumberformat: large integers survive as inline strings"

proc testLargeIntegersAsSharedStrings() =
  let path = getTempDir() / "xl-numbers-shared.xlsx"
  writeDataset(path, XlsxWriteOptions(stringMode: wsmSharedTemp,
                                    largeIntegersAsText: true))
  let archive = openZip(path)
  let sheet = archive.readEntry("xl/worksheets/sheet1.xml")
  let strings = archive.readEntry("xl/sharedStrings.xml")
  requireContains(sheet, "t=\"s\"")
  requireContains(sheet, "<v>42</v>")
  requireContains(strings, "<t>9007199254740993</t>")
  requireContains(strings, "<t>18446744073709551615</t>")
  requireContains(strings, "<t>-9223372036854775808</t>")
  archive.close()

  let values = readValues(path)
  doAssert values[0] == (0, sctNumber, "42")
  doAssert values[3] == (3, sctSharedString, "9007199254740993")
  doAssert values[4] == (4, sctSharedString, "18446744073709551615")
  doAssert values[5] == (5, sctSharedString, "-9223372036854775808")
  removeFile(path)
  echo "tnumberformat: large integers survive as shared strings"

proc testFormulaAndNonFinite() =
  let path = getTempDir() / "xl-numbers-formula.xlsx"
  var writer = openStreamingWriter(path, "Formula",
                                   XlsxWriteOptions(largeIntegersAsText: true))
  writer.beginRow(1)
  writer.writeCell(1, numberCell(9007199254740993'i64, formula = "A2+1"))
  writer.endRow()
  expectWriteError(proc() = writer.writeCell(2, numberCell(Inf)))
  expectWriteError(proc() = writer.writeCell(2, numberCell(NaN)))
  writer.close()

  let archive = openZip(path)
  let sheet = archive.readEntry("xl/worksheets/sheet1.xml")
  requireContains(sheet, "t=\"str\"")
  requireContains(sheet, "<f>A2+1</f><v>9007199254740993</v>")
  archive.close()

  var found = false
  var reader = openReader(path)
  for row in reader.sheet(0).rows:
    for cell in row.cells:
      if cell.hasFormula:
        doAssert cell.formula == "A2+1"
        doAssert cell.value == "9007199254740993"
        found = true
  reader.close()
  doAssert found
  removeFile(path)
  echo "tnumberformat: formula results and invalid float handling work"

testFormatting()
testCellTypes()
testNumericCells()
testLargeIntegersAsInlineStrings()
testLargeIntegersAsSharedStrings()
testFormulaAndNonFinite()
echo "tnumberformat: all number formatting tests passed"
