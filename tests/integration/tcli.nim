## Integration tests for the `xl` command-line utilities (Phase 4.3).

import std/[os, strutils]
import ../../src/xlsx
import ../../tools/xlsx_cli

const Fixture = "tests/fixtures/openpyxl/hidden_sheets.xlsx"

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc tempPath(name: string, extension = "xlsx"): string =
  getTempDir() / "xl-cli-" & name & "." & extension

proc requireContains(haystack, needle: string) =
  doAssert haystack.contains(needle), "missing: " & needle & "\n" & haystack

proc writeSample(path: string, first: int, extra: bool) =
  var writer = openStreamingWriter(
    path, options = XlsxWriteOptions(compression: false))
  writer.writeRow(1, @[numberCell(first), textCell("x")])
  if extra:
    writer.writeRow(2, @[textCell("new")])
  writer.close()

proc testCsvField() =
  doAssert xlCsvField("") == ""
  doAssert xlCsvField("plain") == "plain"
  doAssert xlCsvField("a,b") == "\"a,b\""
  doAssert xlCsvField("a\"b") == "\"a\"\"b\""
  doAssert xlCsvField("a\nb") == "\"a\nb\""

proc testInfoAndDump(root: string) =
  let path = root / Fixture
  let info = infoText(path)
  requireContains(info, "sheets: 3")
  requireContains(info, "Sheet [visible] dimension=A1:D5")
  requireContains(info, "Hidden [hidden]")
  requireContains(info, "VeryHidden [veryHidden]")
  let dump = dumpText(path, "1")
  requireContains(dump, "Sheet\tA1\ts\tLastName")
  requireContains(dump, "Sheet\tB2\tn\t10")
  doAssert not dump.contains("Hidden\t"), "sheet selector must filter sheets"
  doAssert dumpText(path, "Hidden") == dumpText(path, "2")

proc testCsv(root: string) =
  let path = root / Fixture
  let text = csvText(path, "1")
  requireContains(text, "LastName, Sales,Country ,Quarter\n")
  requireContains(text, "Bill,10,USA,Q1\n")
  let destination = tempPath("export", "csv")
  doAssert runCli(@["to-csv", path, "--sheet", "1", "--output", destination]) == 0
  doAssert readFile(destination) == text
  removeFile(destination)

proc testDiff() =
  let left = tempPath("left")
  let right = tempPath("right")
  writeSample(left, 1, false)
  writeSample(right, 2, true)
  let same = diffText(left, left)
  doAssert same.code == 0
  doAssert same.text == "identical\n"
  let changed = diffText(left, right)
  doAssert changed.code == 1
  requireContains(changed.text, "changed 0!A1: n:1 -> n:2")
  requireContains(changed.text, "added 0!A2: inlineStr:new")
  doAssert runCli(@["diff", left, right]) == 1
  removeFile(left)
  removeFile(right)

proc testValidate(root: string) =
  let valid = validateText(root / Fixture)
  doAssert valid.code == 0
  requireContains(valid.text, "sheets: 3 cells: 27")
  requireContains(valid.text, "valid\n")
  let broken = tempPath("broken", "txt")
  writeFile(broken, "not a workbook")
  let invalid = validateText(broken)
  doAssert invalid.code == 2
  requireContains(invalid.text, "read error")
  requireContains(invalid.text, "invalid\n")
  removeFile(broken)

proc testDispatch(root: string) =
  doAssert runCli(@["--help"]) == 0
  doAssert runCli(@["bogus"]) == 2
  doAssert runCli(@["info"]) == 2
  doAssert runCli(@["validate", root / Fixture]) == 0

when isMainModule:
  let root = repoRoot()
  testCsvField()
  testInfoAndDump(root)
  testCsv(root)
  testDiff()
  testValidate(root)
  testDispatch(root)
  echo "tests/integration/tcli.nim: OK"
