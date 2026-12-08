## Identity and locality tests for the v2 editor (PLAN-V2, phase 2c).
##
## Identity: open a workbook and save it without edits; every part keeps its raw
## compressed bytes. Locality: edit one worksheet and save; only that sheet part
## changes, every other part stays byte-identical.

import std/[json, os, tables]
import ../../src/xlsx/book/workbook
import ../../src/xlsx/zipio

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc fixtureList(root: string): seq[string] =
  let reference = parseFile(root / "tests" / "fixtures" / "reference.json")
  for fixture in reference["fixtures"]:
    let path = root / fixture["path"].getStr
    if fileExists(path):
      result.add path

proc rawParts(path: string): Table[string, string] =
  let zip = openZip(path)
  try:
    for entry in zip.entries:
      if entry.kind == zkDirectory:
        continue
      let raw = zip.rawEntryData(entry.name)
      var bytes = newString(raw.len)
      if raw.len > 0:
        copyMem(bytes[0].addr, raw.data, raw.len)
      result[entry.name] = bytes
  finally:
    zip.close()

proc tempCopy(source: string, suffix: string): string =
  result = getTempDir() / ("xl-identity-" & suffix & "-" & $getCurrentProcessId())
  copyFile(source, result)

block: # identity: save without edits keeps every part byte-identical
  let root = repoRoot()
  let fixtures = fixtureList(root)
  doAssert fixtures.len > 0, "no fixtures"
  var checked = 0
  for fixture in fixtures:
    let before = rawParts(fixture)
    let path = tempCopy(fixture, "ident")
    var book = openWorkbookDocument(path)
    try:
      # Parse every sheet but change nothing, then save in place.
      for i in 0 ..< book.sheets.len:
        book.sheets[i].ensureLoaded(book.pkg)
      saveWorkbookDocument(book)
    finally:
      book.close()
    let after = rawParts(path)
    doAssert after.len == before.len, "part count changed: " & fixture
    for name, bytes in before:
      doAssert after.hasKey(name), "missing part: " & name & " in " & fixture
      doAssert after[name] == bytes,
        "part changed without edits: " & name & " in " & fixture
    removeFile(path)
    inc checked
  doAssert checked == fixtures.len
  echo "tbookidentity: ", checked, " fixtures kept byte-identical"

block: # locality: editing one sheet only rewrites that sheet part
  let root = repoRoot()
  # Pick a fixture with at least one worksheet.
  var target = ""
  for fixture in fixtureList(root):
    let book = openWorkbookDocument(fixture)
    let hasSheet = book.sheets.len > 0
    book.close()
    if hasSheet:
      target = fixture
      break
  doAssert target.len > 0, "no fixture with a sheet"

  let before = rawParts(target)
  let path = tempCopy(target, "local")
  var book = openWorkbookDocument(path)
  try:
    let sheet = book.sheets[0]
    sheet.ensureLoaded(book.pkg)
    # Change A1 to a distinctive number and mark the sheet edited.
    sheet.document.model.setCell(0, 0,
      XlsxCellValue(kind: xckNumber, number: 12345.0, stringIndex: -1))
    markEdited(sheet)
    saveWorkbookDocument(book)
  finally:
    book.close()

  let after = rawParts(path)
  doAssert after.len == before.len, "part count changed"
  let changedSheet = "xl/worksheets/sheet1.xml"
  var changedCount = 0
  for name, bytes in before:
    if after[name] != bytes:
      inc changedCount
  # Only the edited worksheet may differ.
  doAssert changedCount == 1,
    "expected exactly one changed part, got " & $changedCount
  doAssert before[changedSheet] != after[changedSheet],
    "the edited sheet did not change"

  # The edit is present and re-parses to the same value.
  var check = openWorkbookDocument(path)
  try:
    check.sheets[0].ensureLoaded(check.pkg)
    doAssert check.sheets[0].document.model.cell(0, 0).number == 12345.0
  finally:
    check.close()
  removeFile(path)
  echo "tbookidentity: locality on ", target.splitPath.tail

echo "tbookidentity: ok"
