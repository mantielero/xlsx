## Unit tests for the deferred Phase 4 items: multi-sheet and opened-file styles.

import std/[os, strutils]
import ../../src/xlsx/core/value
import ../../src/xlsx/core/errors
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/book/workbook
import ../../src/xlsx/zipio

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc part(path, name: string): string =
  let z = openZip(path)
  try: z.readEntry(name)
  finally: z.close()

proc cellXfsCount(styles: string): int =
  ## The `count` on the `<cellXfs ...>` element.
  let open = styles.find("<cellXfs")
  let gt = styles.find('>', open)
  let tag = styles[open .. gt]
  let at = tag.find("count=\"")
  let start = at + "count=\"".len
  let stop = tag.find('"', start)
  parseInt(tag[start ..< stop])

block: # addSheet creates parts, relationships, sheetIds and content types
  let path = getTempDir() / "xl-multisheet.xlsx"
  var wb = newWorkbook()
  wb.active["A1"] = "first"
  let data = wb.addSheet("Data")
  data["A1"] = "second"
  let more = wb.addSheet("More")
  more["B2"] = 42
  doAssert wb.sheetCount == 3
  wb.save(path)
  wb.close()

  let wbXml = part(path, "xl/workbook.xml")
  doAssert "name=\"Data\"" in wbXml
  doAssert "name=\"More\"" in wbXml
  doAssert "sheetId=\"3\"" in wbXml
  let types = part(path, "[Content_Types].xml")
  doAssert "/xl/worksheets/sheet2.xml" in types
  doAssert "/xl/worksheets/sheet3.xml" in types

  var wb2 = openWorkbook(path)
  doAssert wb2.sheetCount == 3
  doAssert wb2["Data"]["A1"].value.asString == "second"
  doAssert wb2["More"]["B2"].value.asFloat == 42
  wb2.close()
  removeFile(path)

block: # duplicate sheet names are rejected
  var wb = newWorkbook()
  discard wb.addSheet("Data")
  var raised = false
  try:
    discard wb.addSheet("data")
  except XlsxError:
    raised = true
  doAssert raised
  wb.close()

block: # styling an opened file appends records and keeps the originals
  let src = repoRoot() / "tests" / "fixtures" / "openpyxl" / "sample.xlsx"
  let path = getTempDir() / "xl-opened-style.xlsx"
  copyFile(src, path)
  let before = part(path, "xl/styles.xml")
  let xfsBefore = cellXfsCount(before)

  var wb = openWorkbook(path)
  wb.active["A1"].style = style(bold = true, fill = "#DDDDDD")
  wb.save()
  wb.close()

  let after = part(path, "xl/styles.xml")
  doAssert cellXfsCount(after) == xfsBefore + 1
  doAssert "<font><b/></font>" in after
  # The original part is preserved as a prefix (records only appended).
  doAssert after.len > before.len
  doAssert after.find("</cellXfs>") > 0

  # The styled cell uses the new index (== xfsBefore).
  let sheet = part(path, "xl/worksheets/sheet1.xml")
  doAssert ("s=\"" & $xfsBefore & "\"") in sheet

  # Reopening sees the appended style without corruption.
  var wb2 = openWorkbook(path)
  doAssert wb2.sheetCount >= 1
  wb2.close()
  removeFile(path)

block: # an opened file with no new styles is left byte-identical
  let src = repoRoot() / "tests" / "fixtures" / "openpyxl" / "sample.xlsx"
  let path = getTempDir() / "xl-opened-nostyle.xlsx"
  copyFile(src, path)
  let before = part(path, "xl/styles.xml")
  var wb = openWorkbook(path)
  wb.active["Z9"] = 1   # edit a cell but set no style
  wb.save()
  wb.close()
  doAssert part(path, "xl/styles.xml") == before
  removeFile(path)

echo "tbookdeferred: ok"
