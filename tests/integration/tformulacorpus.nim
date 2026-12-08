## Integration test for Phase 7.4: every formula in the licensed corpus parses.
##
## Every fixture listed in `tests/fixtures/reference.json` is opened with the
## streaming reader; each formula cell yielded by `sheet.rows` is run through
## `parseFormula`. A parse error fails the test and names the fixture and cell.

import std/[json, os]
import ../../src/xlsx

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc run() =
  let root = repoRoot()
  let reference = parseFile(root / "tests" / "fixtures" / "reference.json")
  var
    fixtures = 0
    formulas = 0
  for fixture in reference["fixtures"]:
    let path = root / fixture["path"].getStr
    if not fileExists(path):
      continue
    inc fixtures
    var reader = openReader(path)
    try:
      for sheet in reader.sheets:
        for row in sheet.rows:
          for cell in row.cells:
            if not cell.hasFormula or cell.formula.len == 0:
              continue
            inc formulas
            try:
              discard parseFormula(cell.formula)
            except XlsxFormulaError as e:
              raise newException(XlsxError,
                path & " " & sheet.name & "!" & cell.reference & ": " &
                cell.formula & " -> " & e.msg)
    finally:
      reader.close()
  doAssert fixtures > 0, "no fixtures were read"
  doAssert formulas > 0, "no formulas were found in the corpus"
  echo "tformulacorpus: ", fixtures, " fixtures, ", formulas,
    " formulas parsed"

run()
