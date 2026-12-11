#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Executable examples for `docs/COMPAT.md`.
##
## Every example writes to the system temporary directory and asserts its own
## result, so `nimble example` verifies the documented API without leaving
## workbooks in the repository.

import std/[options, os, strutils, times]
import xlsx
import xlsx/book/bookapi as bookapi
import ../tools/xlsx_cli

proc tempPath(name: string): string =
  getTempDir() / "xl-compat-" & name & ".xlsx"

proc editorExample() =
  ## The v2 editor: create, write and read back a workbook.
  let path = tempPath("editor")
  var workbook = bookapi.newWorkbook("Hello")
  let sheet = workbook.active
  sheet["A1"] = "English:"
  sheet["B1"] = "Hello"
  workbook.save(path)
  workbook.close()

  var loaded = bookapi.openWorkbook(path)
  doAssert loaded.active["A1"].value.asString == "English:"
  doAssert loaded.active["B1"].value.asString == "Hello"
  loaded.close()
  removeFile(path)

proc streamingExample() =
  ## Constant-memory write followed by a bounded-memory read.
  let path = tempPath("stream")
  var writer = openStreamingWriter(
    path, "Data", XlsxWriteOptions(compression: false))
  writer.writeRow(1, @[textCell("Name"), numberCell(42)])
  writer.close()

  var reader = openReader(path)
  defer:
    reader.close()
    removeFile(path)
  let sheet = reader.sheet(0)
  var firstRow: seq[string] = @[]
  for row in sheet.rows:
    for cell in row.cells:
      firstRow.add cell.value
  doAssert firstRow == @["Name", "42"]

xlType:
  type Person = object
    name {.xlColumn: "Full Name".}: string
    nickname: Option[string]
    born: DateTime

proc typedExample() =
  ## Objects become header rows and cell values; empty options round-trip.
  let born = dateTime(2020, mJan, 2, 3, 4, 5, zone = utc())
  let people = @[Person(name: "Ada", nickname: none(string), born: born)]
  let data = toSheet(people)
  doAssert data.header == @["Full Name", "nickname", "born"]

  let path = tempPath("typed")
  var writer = openStreamingWriter(path)
  writer.writeSheet(data)
  writer.close()

  var reader = openReader(path)
  defer:
    reader.close()
    removeFile(path)
  let loaded = fromSheet[Person](reader.sheet(0))
  doAssert loaded[0].name == "Ada"
  doAssert loaded[0].nickname.isNone
  doAssert loaded[0].born == born

proc autofitExample() =
  ## Fit column widths and row heights without loading a font.
  let born = dateTime(2020, mJan, 2, 3, 4, 5, zone = utc())
  let data = toSheet(@[Person(name: "Ada", nickname: some("first\nsecond"),
                              born: born)])
  let path = tempPath("autofit")
  var writer = openStreamingWriter(path)
  writer.writeSheet(data, 1, XlsxAutoFitOptions(enabled: true))
  writer.close()

  let result = validateText(path)
  doAssert result.code == 0
  doAssert result.text.contains("sheets: 1")
  removeFile(path)

proc cliExample() =
  ## The CLI commands are pure functions before they are shell commands.
  let path = tempPath("cli")
  var writer = openStreamingWriter(path, "Data")
  writer.writeRow(1, @[textCell("a,b"), numberCell(7)])
  writer.close()

  doAssert xlCsvField("a,b") == "\"a,b\""
  doAssert csvText(path, "1").startsWith("\"a,b\",7\n")
  doAssert runCli(@["validate", path]) == 0
  removeFile(path)

proc chartExample() =
  ## Write a line chart and read its typed metadata back.
  let path = tempPath("charts")
  var series = XlsxChartSeries(name: "Revenue", nameRef: "Sheet1!$B$1",
    categoryRef: "Sheet1!$A$2:$A$4", valueRef: "Sheet1!$B$2:$B$4")
  var chart = XlsxChart(chartType: xctLine, title: "Revenue by quarter",
    series: @[series], anchor: XlsxImageAnchor(kind: xiakTwoCell,
      fromCol: 0, fromRow: 0, fromColOffset: 0, fromRowOffset: 0,
      toCol: 8, toRow: 16, toColOffset: 0, toRowOffset: 0))
  var writer = openStreamingWriter(path, "Sheet1",
    XlsxWriteOptions(compression: false))
  writer.setCharts(@[chart])
  writer.close()

  let reader = openReader(path)
  defer: reader.close()
  doAssert reader.sheet(0).charts.len == 1
  doAssert reader.sheet(0).charts[0].chartType == xctLine
  doAssert reader.sheet(0).charts[0].title == "Revenue by quarter"
  doAssert reader.sheet(0).charts[0].series[0].name == "Revenue"
  removeFile(path)

when isMainModule:
  editorExample()
  streamingExample()
  typedExample()
  autofitExample()
  cliExample()
  chartExample()
  echo "examples/compat.nim: OK"
