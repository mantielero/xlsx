## Differential read tests for Phase 2, task 2.8: streaming reader.
##
## `tests/fixtures/reference.json` contains canonical values precomputed with
## calamine 0.38.0 and checked against openpyxl 3.1.5. Unlike the task 0.4 test,
## which pins the baseline `xl.load` gaps, this test compares the streaming
## reader against every reference cell: no curated difference is allowed.
## It also rejects non-empty streamed cells absent from the reference.

import std/[json, math, os, strutils, tables, times]
import ../../src/xlsx/reader

proc closeTo(left, right: float): bool =
  abs(left - right) <= 1e-12 * max(1.0, abs(right))

proc expectedNumber(node: JsonNode): float =
  if node.hasKey("number"):
    node["number"].getFloat
  else:
    parseFloat(node["text"].getStr)

proc expectedText(node: JsonNode): string =
  case node["kind"].getStr
  of "number", "date":
    if node.hasKey("number"): $node["number"].getFloat else: node["text"].getStr
  else:
    node["text"].getStr

proc streamMatches(expected: JsonNode, cell: XlsxStreamCell): bool =
  case expected["kind"].getStr
  of "number":
    if cell.kind != sctNumber:
      return false
    try:
      closeTo(parseFloat(cell.value), expectedNumber(expected))
    except ValueError:
      false
  of "date":
    if cell.kind != sctDate:
      return false
    if expected.hasKey("number"):
      try:
        closeTo(parseFloat(cell.value), expectedNumber(expected))
      except ValueError:
        false
    else:
      cell.dateTimeValue.format("yyyy-MM-dd") == expected["text"].getStr
  of "dateIso":
    cell.kind == sctDate and
      cell.dateTimeValue.format("yyyy-MM-dd") == expected["text"].getStr
  of "boolean":
    if cell.kind != sctBoolean:
      return false
    cell.boolValue == (expected["text"].getStr == "TRUE")
  of "error":
    cell.kind == sctError and cell.value == expected["text"].getStr
  of "string":
    cell.kind in {sctSharedString, sctStr, sctInlineStr} and
      cell.value == expected["text"].getStr
  else:
    raise newException(ValueError, "unsupported reference kind: " &
      expected["kind"].getStr)

proc run(referencePath: string) =
  let reference = parseFile(referencePath)
  if reference["schemaVersion"].getInt != 1:
    raise newException(ValueError, "unsupported reference schema")

  var
    checkedCells = 0
    checkedSheets = 0
    checkedFixtures = 0

  for fixture in reference["fixtures"]:
    let path = fixture["path"].getStr
    if not fileExists(path):
      raise newException(ValueError, "missing fixture: " & path)

    let reader = openReader(path)
    defer: reader.close()
    inc checkedFixtures

    for expectedSheet in fixture["expected"]["sheets"]:
      let sheetName = expectedSheet["name"].getStr
      var
        wanted = initTable[string, JsonNode]()
        seen = initTable[string, bool]()
      for referenceCell, expectedCell in expectedSheet["cells"]:
        wanted[referenceCell] = expectedCell

      let sheet = reader.sheet(sheetName)
      inc checkedSheets
      for row in sheet.rows:
        for cell in row.cells:
          if wanted.hasKey(cell.reference):
            if seen.hasKey(cell.reference):
              raise newException(ValueError, "duplicate streamed cell: " &
                path & "/" & sheetName & "!" & cell.reference)
            seen[cell.reference] = true
            inc checkedCells
            if not streamMatches(wanted[cell.reference], cell):
              raise newException(ValueError, "streamed value differs: " &
                path & "/" & sheetName & "!" & cell.reference &
                ": expected " & expectedText(wanted[cell.reference]) &
                ", got " & $cell.kind & "/" & cell.value)
          elif not cell.isEmpty:
            raise newException(ValueError, "unexpected streamed cell: " &
              path & "/" & sheetName & "!" & cell.reference & "=" & cell.value)

      for referenceCell in wanted.keys:
        if not seen.hasKey(referenceCell):
          raise newException(ValueError, "reference cell not streamed: " &
            path & "/" & sheetName & "!" & referenceCell)

  echo "tdifferential_stream: ", checkedFixtures, " fixtures, ",
    checkedSheets, " sheets, ", checkedCells,
    " cells match calamine/openpyxl with 0 curated differences"

when isMainModule:
  var root = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(root)
  run(root / "tests" / "fixtures" / "reference.json")
