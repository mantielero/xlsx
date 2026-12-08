## Unit tests for Phase 7.5: `fullCalcOnLoad` write option.

import std/[os, strutils]
import ../../src/xlsx
import ../../src/xlsx/zipio

proc readWorkbook(path: string): string =
  let archive = openZip(path)
  try:
    result = archive.readEntry("xl/workbook.xml")
  finally:
    archive.close()

block: # emitted by default, matching Excel/XlsxWriter byte for byte
  let path = getTempDir() / "xl-fullcalc-default.xlsx"
  var writer = openStreamingWriter(path)
  writer.writeRow(1, @[numberCell(1, formula = "1+1")])
  writer.close()
  # Fragment produced by jmcnamara/XlsxWriter for a default workbook.
  doAssert "<calcPr calcId=\"124519\" fullCalcOnLoad=\"1\"/>" in readWorkbook(path)
  removeFile(path)

block: # omitted when the option is off
  let path = getTempDir() / "xl-fullcalc-off.xlsx"
  var writer = openStreamingWriter(path,
    options = XlsxWriteOptions(fullCalcOnLoad: false))
  writer.writeRow(1, @[numberCell(1, formula = "1+1")])
  writer.close()
  doAssert "calcPr" notin readWorkbook(path)
  removeFile(path)

block: # calcPr follows the definedNames block (schema order)
  let path = getTempDir() / "xl-fullcalc-order.xlsx"
  var writer = openStreamingWriter(path)
  writer.setDefinedNames(@[XlsxDefinedName(name: "Total", value: "Sheet1!$A$1")])
  writer.writeRow(1, @[numberCell(1)])
  writer.close()
  let xml = readWorkbook(path)
  doAssert xml.find("</definedNames>") < xml.find("<calcPr")
  doAssert xml.find("<calcPr") < xml.find("</workbook>")
  removeFile(path)

echo "tfullcalc: ok"
