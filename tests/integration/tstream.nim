## Integration tests for Phase 2, tasks 2.1, 2.2 and 2.4: the streaming row
## iterator, the three sharedStrings storage modes and formula reading.
##
## The new reader is additive and must work on the whole fixture corpus, on
## values with every XML cell type and on gaps in rows and row numbers. The
## corpus smoke test also checks that Strict OOXML sheets are discovered. The
## sharedStrings test checks that memory, lazy and mmap modes decode rich text,
## entities, OOXML escapes and phonetic runs identically, and that the mmap
## temporary file is removed on close.

import std/[json, os, strutils, tempfiles, times]
import ../../src/xlsx/opc
import ../../src/xlsx/reader

const
  CraftedSheetXml = """<?xml version="1.0" encoding="UTF-8"?>
<x:worksheet xmlns:x="http://purl.oclc.org/ooxml/spreadsheetml/main">
<x:sheetData>
<x:row r="1"><x:c r="A1" t="str"><x:f>&quot;a&quot;&amp;&quot;b&quot;</x:f><x:v>a&amp;b</x:v></x:c><x:c r="C1" t="n"><x:v>2</x:v></x:c></x:row>
<x:row r="3"><x:c r="B3" t="inlineStr"><x:is><x:r><x:t>inline </x:t></x:r><x:r><x:t>rich</x:t></x:r></x:is></x:c><x:c><x:v>7</x:v></x:c></x:row>
</x:sheetData>
</x:worksheet>"""

const
  CraftedSharedStringsXml = """<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="5" uniqueCount="5"><si><t>plain &amp; simple</t></si><si><r><t>rich </t></r><r><t>run</t></r></si><si><t>visible</t><rPh sb="0" eb="3"><t>PHONETIC</t></rPh></si><si><t>x_x0041_y</t></si><si><r><t>last</t></r></si></sst>"""
  CraftedSharedSheetXml = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row><row r="2"><c r="A2" t="s"><v>1</v></c></row><row r="3"><c r="A3" t="s"><v>2</v></c></row><row r="4"><c r="A4" t="s"><v>3</v></c></row><row r="5"><c r="A5" t="s"><v>4</v></c></row></sheetData></worksheet>"""
  CraftedDateStylesXml = """<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="165" formatCode="yyyy-mm-dd"/></numFmts><cellXfs count="5"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="165"/><xf numFmtId="0"/><xf numFmtId="46"/></cellXfs></styleSheet>"""
  CraftedDateSheetXml = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" s="1"><v>0</v></c></row><row r="2"><c r="A2" s="2"><v>1</v></c></row><row r="3"><c r="A3" t="d"><v>2021-01-01T02:00:00+02:00</v></c></row><row r="4"><c r="A4" s="3"><v>1</v></c></row><row r="5"><c r="A5" s="4"><v>0.5</v></c></row></sheetData></worksheet>"""
  CraftedFormulaSheetXml = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
<row r="1">
<c r="A1"><f t="shared" ref="A1:A3" si="0">SUM($A$1:A1)+LOG10(A1)+IF(A1="A1",'Sheet 2'!B1,Table1[[#This Row],[A1]])</f><v>1</v></c>
<c r="B1"><f t="array" ref="B1:B2">B1*2</f><v>2</v></c>
</row>
<row r="2">
<c r="A2"><f t="shared" si="0"/><v>2</v></c>
<c r="C2"><f>1+1</f><v>2</v></c>
</row>
<row r="3"><c r="A3" t="str"><f t="shared" si="0"/><v>ok</v></c></row>
<row r="5">
<c r="D5"><f t="shared" ref="D5:E6" si="1">d5+$D$5+D$5+$D5</f><v>4</v></c>
<c r="E5"><f t="shared" si="1"/><v>5</v></c>
</row>
<row r="6">
<c r="D6"><f t="shared" si="1"/><v>6</v></c>
<c r="E6"><f t="shared" si="1"/><v>7</v></c>
</row>
</sheetData></worksheet>"""

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc cellKey(cell: XlsxStreamCell): string =
  let kind = if cell.isEmpty: "empty" else: $cell.kind
  cell.reference & ":" & kind & ":" & cell.value

proc assertRows(reader: XlsxReader, sheetName: string,
                expected: openArray[seq[string]]) =
  var index = 0
  for row in reader.sheet(sheetName).rows:
    doAssert index < expected.len,
      "too many rows in " & sheetName & ": " & $row.number
    var actual: seq[string] = @[]
    for cell in row.cells:
      actual.add cellKey(cell)
    doAssert actual == expected[index],
      "row " & $row.number & " of " & sheetName & ": expected " &
      $expected[index] & ", got " & $actual
    inc index
  doAssert index == expected.len,
    "expected " & $expected.len & " rows in " & sheetName & ", got " & $index

proc smokeAllFixtures(root: string) =
  let reference = parseFile(root / "tests" / "fixtures" / "reference.json")
  doAssert reference["schemaVersion"].getInt == 1
  var
    fixtures = 0
    rows = 0

  for fixture in reference["fixtures"]:
    let path = root / fixture["path"].getStr
    doAssert fileExists(path), "missing fixture: " & path
    let reader = openReader(path)
    try:
      let expectedSheets = fixture["expected"]["sheets"]
      doAssert reader.count == expectedSheets.len,
        "sheet count changed: " & path

      var names: seq[string] = @[]
      for name in reader.sheetNames:
        names.add name
      for i in 0 ..< expectedSheets.len:
        let sheet = expectedSheets[i]
        doAssert names[i] == sheet["name"].getStr,
          "sheet name changed in " & path

      for sheet in reader.sheets:
        for row in sheet.rows:
          inc rows
    finally:
      reader.close()
    inc fixtures

  doAssert fixtures == reference["fixtures"].len
  echo "tstream: opened and streamed ", fixtures, " fixtures (", rows, " rows)"

proc assertFixtureValues(root: string) =
  let datePath = root / "tests" / "fixtures" / "calamine" / "date.xlsx"
  let dateReader = openReader(datePath)
  try:
    doAssert dateReader.count == 1
    assertRows(dateReader, "Sheet1", @[
      @["A1:d:44197", "B1:n:15"],
      @["A2:d:44198", "B2:n:16"],
      @["A3:d:10.6320601851852", "B3:n:17"]
    ])
    var serialDates: seq[DateTime] = @[]
    for row in dateReader.sheet(0).rows:
      for cell in row.cells:
        if not cell.isEmpty:
          discard cell.numberValue
      let converted = row.cells[0].dateTimeValue
      serialDates.add converted
      doAssert row.cells[0].timeValue == converted.toTime
    doAssert serialDates[0] == dateTime(2021, mJan, 1, zone = utc())
    doAssert serialDates[1] == dateTime(2021, mJan, 2, zone = utc())
    doAssert serialDates[2] == dateTime(1900, mJan, 10, hour = 15,
                                        minute = 10, second = 10, zone = utc())
  finally:
    dateReader.close()

  let typesPath = root / "tests" / "fixtures" / "libxlsxwriter" / "types02.xlsx"
  let typesReader = openReader(typesPath)
  try:
    assertRows(typesReader, "Sheet1", @[
      @["A1:b:1"],
      @["A2:b:0"]
    ])
    var values: seq[bool] = @[]
    for row in typesReader.sheet(0).rows:
      values.add row.cells[0].boolValue
    doAssert values == @[true, false]
  finally:
    typesReader.close()

  let sharedPath = root / "tests" / "fixtures" / "calamine" /
    "rich_text_shared_strings.xlsx"
  let sharedReader = openReader(sharedPath)
  try:
    assertRows(sharedReader, "Feuil1", @[
      @["A1:s:test1"],
      @["A2:s:test2 other"],
      @["A3:s:test3 aaa"],
      @["A4:s:test4"]
    ])
  finally:
    sharedReader.close()

  let inlinePath = root / "tests" / "fixtures" / "closedxml" /
    "inlined_richtext.xlsx"
  let inlineReader = openReader(inlinePath)
  try:
    var rowNumber = 0
    for row in inlineReader.sheet(0).rows:
      if rowNumber == 1:
        doAssert cellKey(row.cells[0]) == "A2:n:1"
        doAssert cellKey(row.cells[1]) == "B2:inlineStr:2006"
        doAssert cellKey(row.cells[2]) == "C2:n:41642339.56"
      inc rowNumber
    doAssert rowNumber == 28
  finally:
    inlineReader.close()

  let errorsPath = root / "tests" / "fixtures" / "calamine" / "errors.xlsx"
  let errorsReader = openReader(errorsPath)
  try:
    let expected = @[
      "A1:e:#DIV/0!",
      "A2:e:#NAME?",
      "A3:e:#VALUE!",
      "A4:e:#NULL!",
      "A5:e:#REF!",
      "A6:e:#NUM!",
      "A7:e:#N/A"
    ]
    var index = 0
    for row in errorsReader.sheet(0).rows:
      if index >= expected.len:
        break
      doAssert row.cells.len == 1
      doAssert cellKey(row.cells[0]) == expected[index]
      inc index
    doAssert index == expected.len
  finally:
    errorsReader.close()

  let emptyPath = root / "tests" / "fixtures" / "calamine" / "empty_sheet.xlsx"
  let emptyReader = openReader(emptyPath)
  try:
    assertRows(emptyReader, "Sheet1", @[])
  finally:
    emptyReader.close()
  echo "tstream: every streamed cell type produced the expected value"

proc assertStrictAndGaps(root: string) =
  let path = root / "tests" / "fixtures" / "apache_poi" / "SimpleStrict.xlsx"
  let reader = openReader(path)
  try:
    doAssert reader.count == 2
    doAssert reader.sheet(1).name == "Sheet Number 2"
    assertRows(reader, "Sheet1", @[
      @["A1:s:test", "B1:empty:", "C1:n:1"],
      @["A2:s:test 2", "B2:empty:", "C2:n:2"],
      @["A3:empty:", "B3:empty:", "C3:n:3"],
      @["A4:empty:", "B4:empty:", "C4:n:4"],
      @["A5:empty:", "B5:empty:", "C5:n:5"],
      @["A6:empty:", "B6:empty:", "C6:n:6"]
    ])
    assertRows(reader, "Sheet Number 2", @[
      @["A1:s:This is sheet 2"],
      @["A2:s:Stuff"],
      @["A3:n:1", "B3:n:2", "C3:n:3", "D3:n:4", "E3:n:5", "F3:n:6"],
      @["A4:d:1990-01-01"],
      @[],
      @[],
      @["A7:n:10", "B7:empty:", "C7:n:3"]
    ])
    var rows: seq[XlsxStreamRow] = @[]
    for row in reader.sheet(0).rows:
      rows.add row
    doAssert rows[0].cells[1].isEmpty
    doAssert rows[0].cells[1].reference == "B1"
    doAssert rows[0].cells[1].style == -1
    doAssert rows[0].cell(1).isEmpty
    doAssert rows[0].cell("B1").isEmpty
    var secondRows: seq[XlsxStreamRow] = @[]
    for row in reader.sheet(1).rows:
      secondRows.add row
    doAssert secondRows[3].cells[0].dateTimeValue == dateTime(1990, mJan, 1,
                                                             zone = utc())
  finally:
    reader.close()
  echo "tstream: Strict namespaces, gaps and empty rows streamed correctly"

proc assertCraftedTypes(root: string) =
  let source = root / "tests" / "fixtures" / "calamine" / "date.xlsx"
  let target = getTempDir() / "xl-stream-crafted.xlsx"
  copyFile(source, target)

  let pkg = openPackage(target)
  try:
    pkg.markDirty("xl/worksheets/sheet1.xml", CraftedSheetXml)
    pkg.save(target)
  finally:
    pkg.close()

  let reader = openReader(target)
  try:
    assertRows(reader, "Sheet1", @[
      @["A1:str:a&b", "B1:empty:", "C1:n:2"],
      @[],
      @["A3:empty:", "B3:inlineStr:inline rich", "C3:n:7"]
    ])
    var rows: seq[XlsxStreamRow] = @[]
    for row in reader.sheet(0).rows:
      rows.add row
    doAssert rows[0].cells[0].formula == "\"a\"&\"b\""
    doAssert rows[2].cell(2).reference == "C3"
    doAssert not rows[2].cell(2).isEmpty
    doAssert rows[2].cell(2).numberValue == 7.0
  finally:
    reader.close()
    removeFile(target)
  echo "tstream: prefixed elements, formula strings and generated references work"

proc assertDateSystems(root: string) =
  let source = root / "tests" / "fixtures" / "calamine" / "date.xlsx"
  let (dirFile, tempDir) = createTempFile("xl-dates-", ".dir", getTempDir())
  close dirFile
  removeFile(tempDir)
  createDir(tempDir)
  let target = tempDir / "dates.xlsx"
  copyFile(source, target)

  let pkg = openPackage(target)
  try:
    let workbookXml = pkg.readPart("xl/workbook.xml").replace(
      "date1904=\"false\"", "date1904=\"1\"")
    doAssert workbookXml.contains("date1904=\"1\"")
    pkg.markDirty("xl/workbook.xml", workbookXml)
    pkg.markDirty("xl/styles.xml", CraftedDateStylesXml)
    pkg.markDirty("xl/worksheets/sheet1.xml", CraftedDateSheetXml)
    pkg.save(target)
  finally:
    pkg.close()

  let reader = openReader(target)
  try:
    var rows: seq[XlsxStreamRow] = @[]
    for row in reader.sheet(0).rows:
      rows.add row
    doAssert rows[0].cells[0].kind == sctDate
    doAssert rows[0].cells[0].date1904
    doAssert rows[0].cells[0].dateTimeValue == dateTime(1904, mJan, 1,
                                                        zone = utc())
    doAssert rows[1].cells[0].dateTimeValue == dateTime(1904, mJan, 2,
                                                        zone = utc())
    doAssert rows[2].cells[0].kind == sctDate
    doAssert rows[2].cells[0].dateTimeValue == dateTime(2021, mJan, 1,
                                                        zone = utc())
    doAssert rows[3].cells[0].kind == sctNumber
    doAssert rows[4].cells[0].dateTimeValue == dateTime(1904, mJan, 1,
                                                        hour = 12, zone = utc())
  finally:
    reader.close()
  removeFile(target)
  removeDir(tempDir)
  echo "tstream: built-in/custom date styles, 1904 serials and ISO offsets work"

proc cellByReference(rows: seq[XlsxStreamRow], reference: string): XlsxStreamCell =
  for row in rows:
    for cell in row.cells:
      if cell.reference == reference:
        return cell
  doAssert false, "cell not found: " & reference

proc assertFormulas(root: string) =
  const
    SharedA1 = """SUM($A$1:A1)+LOG10(A1)+IF(A1="A1",'Sheet 2'!B1,Table1[[#This Row],[A1]])"""
    SharedA2 = """SUM($A$1:A2)+LOG10(A2)+IF(A2="A1",'Sheet 2'!B2,Table1[[#This Row],[A1]])"""
    SharedA3 = """SUM($A$1:A3)+LOG10(A3)+IF(A3="A1",'Sheet 2'!B3,Table1[[#This Row],[A1]])"""

  let sharedReader = openReader(root / "tests" / "fixtures" / "calamine" /
                                "shared_formula_simple.xlsx")
  try:
    var rows: seq[XlsxStreamRow] = @[]
    for row in sharedReader.sheet(0).rows:
      rows.add row
    doAssert rows.len == 3
    for i in 0 .. 2:
      let cell = rows[i].cell(1)
      doAssert cell.hasFormula
      doAssert cell.formulaType == sftShared
      doAssert cell.formula == "A" & $(i + 1) & "*2"
      doAssert cell.formulaRef == "B1:B3"
      doAssert cell.sharedIndex == 0
      doAssert cell.cachedValue == $(2 * (i + 1))
  finally:
    sharedReader.close()

  let arrayReader = openReader(root / "tests" / "fixtures" / "rust_xlsxwriter" /
                               "array_formula01.xlsx")
  try:
    var rows: seq[XlsxStreamRow] = @[]
    for row in arrayReader.sheet(0).rows:
      rows.add row
    let cell = rows[0].cells[0]
    doAssert cell.hasFormula
    doAssert cell.formulaType == sftArray
    doAssert cell.formula == "SUM(B1:C1*B2:C2)"
    doAssert cell.formulaRef == "A1:A3"
    doAssert cell.sharedIndex == -1
    doAssert cell.cachedValue == "0"
    doAssert not rows[1].cells[0].hasFormula
  finally:
    arrayReader.close()

  let errorsReader = openReader(root / "tests" / "fixtures" / "calamine" /
                                "errors.xlsx")
  try:
    let
      formulas = @["5/0", "A0", "AVERAGE(\"a\",\"b\")", "A1:B1 D1:D9",
                   "[1]Feuil8!A1", "SQRT(-4)", "VLOOKUP(B1,B1,B1,3)"]
      cached = @["#DIV/0!", "#NAME?", "#VALUE!", "#NULL!", "#REF!", "#NUM!",
                 "#N/A"]
    var index = 0
    for row in errorsReader.sheet(0).rows:
      if index >= formulas.len:
        break
      let cell = row.cells[0]
      doAssert cell.formulaType == sftNormal
      doAssert cell.formula == formulas[index]
      doAssert cell.cachedValue == cached[index]
      doAssert cell.kind == sctError
      inc index
    doAssert index == formulas.len
  finally:
    errorsReader.close()

  let strictReader = openReader(root / "tests" / "fixtures" / "apache_poi" /
                                "SimpleStrict.xlsx")
  try:
    var rows: seq[XlsxStreamRow] = @[]
    for row in strictReader.sheet(1).rows:
      rows.add row
    doAssert rows[6].cells[0].formula == "SUM(A3:D3)"
    doAssert rows[6].cells[2].formula == "C3"
    doAssert rows[6].cells[0].cachedValue == "10"
  finally:
    strictReader.close()

  let poiReader = openReader(root / "tests" / "fixtures" / "apache_poi" /
                             "shared_formulas.xlsx")
  try:
    var rows: seq[XlsxStreamRow] = @[]
    for row in poiReader.sheet(0).rows:
      if rows.len == 4:
        break
      rows.add row
    doAssert rows[1].cells[0].formula == "B2"
    doAssert rows[2].cells[0].formula == "B3"
    doAssert rows[2].cells[0].cachedValue == "RequiredAcceptanceDate"
    doAssert rows[2].cells[0].kind == sctStr
  finally:
    poiReader.close()

  let source = root / "tests" / "fixtures" / "calamine" / "date.xlsx"
  let (dirFile, tempDir) = createTempFile("xl-formulas-", ".dir", getTempDir())
  close dirFile
  removeFile(tempDir)
  createDir(tempDir)
  let target = tempDir / "formulas.xlsx"
  copyFile(source, target)

  let pkg = openPackage(target)
  try:
    pkg.markDirty("xl/worksheets/sheet1.xml", CraftedFormulaSheetXml)
    pkg.save(target)
  finally:
    pkg.close()

  let craftedReader = openReader(target)
  try:
    var rows: seq[XlsxStreamRow] = @[]
    for row in craftedReader.sheet(0).rows:
      rows.add row

    let a1 = rows.cellByReference("A1")
    doAssert a1.formulaType == sftShared
    doAssert a1.formula == SharedA1
    doAssert a1.formulaRef == "A1:A3"
    doAssert a1.sharedIndex == 0
    doAssert a1.cachedValue == "1"

    let a2 = rows.cellByReference("A2")
    doAssert a2.formulaType == sftShared
    doAssert a2.formula == SharedA2
    doAssert a2.formulaRef == "A1:A3"
    doAssert a2.sharedIndex == 0
    doAssert a2.cachedValue == "2"

    let a3 = rows.cellByReference("A3")
    doAssert a3.formula == SharedA3
    doAssert a3.kind == sctStr
    doAssert a3.cachedValue == "ok"

    let b1 = rows.cellByReference("B1")
    doAssert b1.formulaType == sftArray
    doAssert b1.formula == "B1*2"
    doAssert b1.formulaRef == "B1:B2"
    doAssert b1.sharedIndex == -1

    let c2 = rows.cellByReference("C2")
    doAssert c2.formulaType == sftNormal
    doAssert c2.formula == "1+1"
    doAssert c2.sharedIndex == -1

    doAssert not rows.cellByReference("B2").hasFormula
    doAssert rows.cellByReference("B2").formulaType == sftNone
    doAssert rows.cellByReference("B2").sharedIndex == -1

    doAssert rows.cellByReference("E5").formula == "e5+$D$5+E$5+$D5"
    doAssert rows.cellByReference("D6").formula == "d6+$D$5+D$5+$D6"
    doAssert rows.cellByReference("E6").formula == "e6+$D$5+E$5+$D6"
  finally:
    craftedReader.close()
    removeFile(target)
    removeDir(tempDir)
  echo "tstream: normal, shared and array formulas read and expanded correctly"

proc assertSheetMetadata(root: string) =
  let hiddenPath = root / "tests" / "fixtures" / "apache_poi" /
    "TwoSheetsOneHidden.xlsx"
  let hiddenReader = openReader(hiddenPath)
  try:
    doAssert hiddenReader.count == 2
    doAssert hiddenReader.sheet(0).name == "Sheet1"
    doAssert hiddenReader.sheet(0).visibility == svHidden
    doAssert hiddenReader.sheet(0).isHidden
    doAssert $hiddenReader.sheet(0).visibility == "hidden"
    doAssert not hiddenReader.sheet(1).isHidden
    doAssert hiddenReader.sheet(1).visibility == svVisible
    doAssert hiddenReader.sheet(0).dimension.reference == "A1"
  finally:
    hiddenReader.close()

  let namesPath = root / "tests" / "fixtures" / "openpyxl" /
    "hidden_sheets.xlsx"
  let namesReader = openReader(namesPath)
  try:
    doAssert namesReader.count == 3
    doAssert namesReader.sheet(1).visibility == svHidden
    doAssert namesReader.sheet(2).visibility == svVeryHidden
    doAssert $namesReader.sheet(2).visibility == "veryHidden"
    doAssert namesReader.definedNames.len == 4
    doAssert namesReader.definedNames[0].name == "name"
    doAssert namesReader.definedNames[0].value == "\"charlie\""
    doAssert namesReader.definedNames[0].sheetIndex == -1
    doAssert not namesReader.definedNames[0].hidden
    doAssert namesReader.definedNames[1].name == "pi"
    doAssert namesReader.definedNames[1].value == "41699"
    doAssert namesReader.definedNames[2].name == "_xlnm.Print_Area"
    doAssert namesReader.definedNames[2].sheetIndex == 0
    doAssert namesReader.definedNames[2].value.contains("$A$1:$D$5")
    doAssert namesReader.definedNames[3].name == "_xlnm.Print_Titles"
    doAssert namesReader.sheet(0).definedNamesFor.len == 4
    doAssert namesReader.sheet(1).definedNamesFor.len == 2
  finally:
    namesReader.close()

  let strictNamesPath = root / "tests" / "fixtures" / "calamine" /
    "strict_iso_paths.xlsx"
  let strictNamesReader = openReader(strictNamesPath)
  try:
    doAssert strictNamesReader.definedNames.len == 1
    let item = strictNamesReader.definedNames[0]
    doAssert item.name == "_xlnm._FilterDatabase"
    doAssert item.sheetIndex == 0
    doAssert item.hidden
    doAssert item.value.contains("ml_out!$A$1:$R$76")
  finally:
    strictNamesReader.close()

  let hidePath = root / "tests" / "fixtures" / "closedxml" /
    "HideUnhide.xlsx"
  let hideReader = openReader(hidePath)
  try:
    let sheet = hideReader.sheet(0)
    doAssert sheet.dimension.reference == "A1:C3"
    doAssert sheet.dimension.firstRow == 0
    doAssert sheet.dimension.firstCol == 0
    doAssert sheet.dimension.lastRow == 2
    doAssert sheet.dimension.lastCol == 2
    doAssert sheet.columns.len == 3
    doAssert sheet.isHidden(0)
    doAssert not sheet.isHidden(1)
    doAssert sheet.isColumnHidden(2)
    doAssert sheet.columns[0].width > 9.0
    doAssert sheet.columns[2].outlineLevel == -1
    var rows: seq[XlsxStreamRow] = @[]
    for row in sheet.rows:
      rows.add row
    doAssert rows.len == 3
    doAssert rows[0].hidden
    doAssert rows[0].isHidden
    doAssert not rows[1].hidden
    doAssert rows[2].hidden
    doAssert rows[1].outlineLevel == -1
  finally:
    hideReader.close()

  let errorsPath = root / "tests" / "fixtures" / "calamine" / "errors.xlsx"
  let errorsMetadataReader = openReader(errorsPath)
  try:
    var rows: seq[XlsxStreamRow] = @[]
    for row in errorsMetadataReader.sheet(0).rows:
      rows.add row
    doAssert rows.len == 20
    doAssert rows[19].number == 20
    doAssert rows[19].hidden
    doAssert errorsMetadataReader.sheet(0).dimension.reference == "A1:A20"
  finally:
    errorsMetadataReader.close()

  let strictPath = root / "tests" / "fixtures" / "apache_poi" /
    "SimpleStrict.xlsx"
  let strictReader = openReader(strictPath)
  try:
    doAssert strictReader.sheet(1).dimension.reference == "A1:F7"
    doAssert strictReader.sheet(1).dimension.lastRow == 6
    doAssert strictReader.sheet(1).dimension.lastCol == 5
  finally:
    strictReader.close()

  let samplePath = root / "tests" / "fixtures" / "openpyxl" / "sample.xlsx"
  let sampleReader = openReader(samplePath)
  try:
    let sheet = sampleReader.sheet(0)
    doAssert sheet.dimension.reference == "A1:Z150"
    doAssert sheet.dimension.lastRow == 149
    doAssert sheet.dimension.lastCol == 25
    doAssert sheet.mergedCells.len == 17
    let merged = sheet.mergedRangeAt("E89")
    doAssert merged.reference == "D89:H89"
    doAssert merged.firstRow == 88
    doAssert merged.firstCol == 3
    doAssert merged.lastRow == 88
    doAssert merged.lastCol == 7
    doAssert sheet.mergedRangeAt("A1").reference == ""
    var rows: seq[XlsxStreamRow] = @[]
    for row in sheet.rows:
      if rows.len == 5:
        break
      rows.add row
    doAssert rows[4].hidden
    doAssert rows[4].outlineLevel == 1
  finally:
    sampleReader.close()
  echo "tstream: sheet visibility, dimensions, merges, names and hidden rows/columns work"

proc assertSharedStringModes(root: string) =
  doAssert defaultReaderOptions().sharedStrings == ssmMemory
  let (dirFile, tempDir) = createTempFile("xl-stream-modes-", ".dir", getTempDir())
  close dirFile
  removeFile(tempDir)
  createDir(tempDir)
  let
    source = root / "tests" / "fixtures" / "calamine" /
      "rich_text_shared_strings.xlsx"
    target = tempDir / "shared.xlsx"
  copyFile(source, target)

  let pkg = openPackage(target)
  try:
    pkg.markDirty("xl/sharedStrings.xml", CraftedSharedStringsXml)
    pkg.markDirty("xl/worksheets/sheet1.xml", CraftedSharedSheetXml)
    pkg.save(target)
  finally:
    pkg.close()

  let expected = @["plain & simple", "rich run", "visible", "xAy", "last"]
  for mode in [ssmMemory, ssmLazy, ssmMmap]:
    let reader = openReader(target, XlsxReaderOptions(
      sharedStrings: mode, tempDir: tempDir))
    try:
      var values: seq[string] = @[]
      for row in reader.sheet(0).rows:
        for cell in row.cells:
          values.add cell.value
      doAssert values == expected, $mode & ": expected " & $expected &
        ", got " & $values
    finally:
      reader.close()

  for path in walkFiles(tempDir / "xl-sharedstrings-*"):
    doAssert false, "mmap temporary file was not removed: " & path
  removeFile(target)
  removeDir(tempDir)
  echo "tstream: memory, lazy and mmap sharedStrings modes agree"

proc main() =
  let root = repoRoot()
  smokeAllFixtures(root)
  assertFixtureValues(root)
  assertStrictAndGaps(root)
  assertCraftedTypes(root)
  assertDateSystems(root)
  assertFormulas(root)
  assertSheetMetadata(root)
  assertSharedStringModes(root)

when isMainModule:
  main()
