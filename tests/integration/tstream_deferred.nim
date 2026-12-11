## Integration tests for deferred worksheet metadata loading.

import std/[options, os, tempfiles, strutils]
import ../../src/xlsx/reader
import ../../src/xlsx/opc

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc assertSameMeta(a, b: XlsxStreamSheet) =
  doAssert a.metadataState() == xmsLoaded
  doAssert b.metadataState() == xmsLoaded
  doAssert a.dimension.reference == b.dimension.reference
  doAssert a.dimension.firstRow == b.dimension.firstRow
  doAssert a.dimension.firstCol == b.dimension.firstCol
  doAssert a.dimension.lastRow == b.dimension.lastRow
  doAssert a.dimension.lastCol == b.dimension.lastCol
  doAssert a.mergedCells.len == b.mergedCells.len
  for i in 0 ..< a.mergedCells.len:
    doAssert a.mergedCells[i].reference == b.mergedCells[i].reference
  doAssert a.columns.len == b.columns.len
  for i in 0 ..< a.columns.len:
    doAssert a.columns[i].first == b.columns[i].first
    doAssert a.columns[i].last == b.columns[i].last
    doAssert a.columns[i].hidden == b.columns[i].hidden
  doAssert a.views.len == b.views.len
  doAssert a.dataValidations.len == b.dataValidations.len
  doAssert a.conditionalFormatting.len == b.conditionalFormatting.len
  doAssert a.tables.len == b.tables.len
  doAssert a.comments.len == b.comments.len
  doAssert a.images.len == b.images.len
  doAssert a.charts.len == b.charts.len
  doAssert a.sparklines.len == b.sparklines.len
  doAssert a.hasExtensions == b.hasExtensions
  doAssert a.printOptions.isSome == b.printOptions.isSome
  doAssert a.pageMargins.isSome == b.pageMargins.isSome
  doAssert a.pageSetup.isSome == b.pageSetup.isSome
  doAssert a.headerFooter.isSome == b.headerFooter.isSome
  doAssert a.printArea.isSome == b.printArea.isSome
  doAssert a.printTitles.isSome == b.printTitles.isSome

proc countRows(sheet: XlsxStreamSheet): int =
  for _ in sheet.rows: inc result

block eagerDefault:
  let r = openReader(repoRoot() / "tests/fixtures/openpyxl/sample.xlsx")
  let s = r.sheet(0)
  doAssert s.metadataState() == xmsLoaded
  doAssert metadataLoaded(s)
  doAssert s.dimension.reference.len > 0
  r.close()

block deferredNotLoadedOnOpen:
  let r = openReader(repoRoot() / "tests/fixtures/openpyxl/sample.xlsx",
                     XlsxReaderOptions(readSheetMetadata: true, deferSheetMetadata: true))
  let s = r.sheet(0)
  doAssert s.metadataState() == xmsDeferred
  doAssert not metadataLoaded(s)
  # rows still work
  doAssert countRows(s) > 0
  doAssert s.metadataState() == xmsDeferred
  r.close()

block deferredLoadBeforeIter:
  let path = repoRoot() / "tests/fixtures/openpyxl/sample.xlsx"
  let eager = openReader(path)
  let deferred = openReader(path,
    XlsxReaderOptions(readSheetMetadata: true, deferSheetMetadata: true))
  let se = eager.sheet(0)
  let sd = deferred.sheet(0)
  doAssert sd.metadataState() == xmsDeferred
  loadSheetMetadata(deferred, sd)
  doAssert sd.metadataState() == xmsLoaded
  assertSameMeta(sd, se)
  doAssert countRows(sd) == countRows(se)
  eager.close()
  deferred.close()

block deferredLoadAfterIter:
  let path = repoRoot() / "tests/fixtures/openpyxl/sample.xlsx"
  let eager = openReader(path)
  let deferred = openReader(path,
    XlsxReaderOptions(readSheetMetadata: true, deferSheetMetadata: true))
  let se = eager.sheet(0)
  let sd = deferred.sheet(0)
  let rowsBefore = countRows(sd)
  doAssert sd.metadataState() == xmsDeferred
  loadSheetMetadata(sd) # convenience overload
  doAssert sd.metadataState() == xmsLoaded
  assertSameMeta(sd, se)
  doAssert rowsBefore == countRows(se)
  # can iterate again after metadata load
  doAssert countRows(sd) == rowsBefore
  eager.close()
  deferred.close()

block idempotent:
  let path = repoRoot() / "tests/fixtures/openpyxl/sample.xlsx"
  let deferred = openReader(path,
    XlsxReaderOptions(readSheetMetadata: true, deferSheetMetadata: true))
  let s = deferred.sheet(0)
  loadSheetMetadata(deferred, s)
  let dim = s.dimension.reference
  let merges = s.mergedCells.len
  loadSheetMetadata(deferred, s)
  loadSheetMetadata(s)
  doAssert s.metadataState() == xmsLoaded
  doAssert s.dimension.reference == dim
  doAssert s.mergedCells.len == merges
  deferred.close()

block disabledNotLoadable:
  let r = openReader(repoRoot() / "tests/fixtures/openpyxl/sample.xlsx",
                     XlsxReaderOptions(readSheetMetadata: false))
  let s = r.sheet(0)
  doAssert s.metadataState() == xmsNotRequested
  var raised = false
  try:
    loadSheetMetadata(r, s)
  except CatchableError:
    raised = true
  doAssert raised
  doAssert s.metadataState() == xmsNotRequested
  r.close()

block closedReader:
  let r = openReader(repoRoot() / "tests/fixtures/openpyxl/sample.xlsx",
                     XlsxReaderOptions(readSheetMetadata: true, deferSheetMetadata: true))
  let s = r.sheet(0)
  r.close()
  var raised = false
  try:
    loadSheetMetadata(s)
  except CatchableError:
    raised = true
  doAssert raised

block wrongReader:
  let a = openReader(repoRoot() / "tests/fixtures/openpyxl/sample.xlsx",
                     XlsxReaderOptions(readSheetMetadata: true, deferSheetMetadata: true))
  let b = openReader(repoRoot() / "tests/fixtures/openpyxl/sample.xlsx",
                     XlsxReaderOptions(readSheetMetadata: true, deferSheetMetadata: true))
  var raised = false
  try:
    loadSheetMetadata(a, b.sheet(0))
  except CatchableError:
    raised = true
  doAssert raised
  a.close(); b.close()

block deferredAllSheetsEquivalent:
  let path = repoRoot() / "tests/fixtures/openpyxl/sample.xlsx"
  let eager = openReader(path)
  let deferred = openReader(path,
    XlsxReaderOptions(readSheetMetadata: true, deferSheetMetadata: true))
  doAssert eager.count == deferred.count
  for i in 0 ..< eager.count:
    let se = eager.sheet(i)
    let sd = deferred.sheet(i)
    doAssert sd.metadataState() == xmsDeferred
    # load some after iter, some before
    if i mod 2 == 0:
      discard countRows(sd)
      loadSheetMetadata(deferred, sd)
    else:
      loadSheetMetadata(deferred, sd)
      discard countRows(sd)
    assertSameMeta(sd, se)
  eager.close(); deferred.close()

echo "tstream_deferred: ok"

block malformedXmlDeferred:
  let src = repoRoot() / "tests/fixtures/openpyxl/sample.xlsx"
  let z = openZip(src)
  let tmp = createTempFile("xlsx-bad-", ".xlsx")
  close(tmp.cfile)
  let w = openZipWriter(tmp.path)
  for e in z.entries:
    let name = e.name
    if name.len == 0 or name.endsWith("/"):
      continue
    if name == "xl/worksheets/sheet1.xml":
      w.addEntry(name, "<worksheet><sheetData><row>") # malformed
    else:
      w.addEntry(name, z.readEntry(name))
  w.close()
  z.close()
  let r = openReader(tmp.path, XlsxReaderOptions(readSheetMetadata: true, deferSheetMetadata: true))
  let s = r.sheet(0)
  var raised = false
  try:
    loadSheetMetadata(r, s)
  except CatchableError:
    raised = true
  doAssert raised
  doAssert s.metadataState() == xmsError
  var raised2 = false
  try:
    loadSheetMetadata(r, s)
  except CatchableError:
    raised2 = true
  doAssert raised2
  doAssert s.metadataState() == xmsError
  r.close()
  removeFile(tmp.path)
