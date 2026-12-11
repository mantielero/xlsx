#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Streaming reader entry point.
##
## This module is additive: the original `xl.load` API is unchanged. Use
## `openReader` when worksheets should be consumed row by row with bounded
## memory instead of being parsed into the workbook model.
##
## Formula cells expose their type, range, `si` index, expanded text and cached
## result. Shared formulas are translated from the master cell to each owning
## cell; array formulas keep their `ref` range on the master cell.
##
## Worksheet metadata is available before iterating rows: sheet visibility,
## declared dimension, merged ranges, column definitions and workbook defined
## names. By default metadata is loaded eagerly during `openReader`. Set
## `deferSheetMetadata=true` (with `readSheetMetadata=true`) to open fast and
## load metadata later with `loadSheetMetadata` (idempotent; reopens the ZIP
## entry, so it works before/after row iteration but not after `close`). Set
## `readSheetMetadata=false` when metadata is not needed at all.
## `readSheetMetadata` takes precedence over `deferSheetMetadata`.
## Streamed rows carry their hidden flag and outline level.
## `readSheetsParallel` and `summarizeSheetsParallel` distribute whole sheets
## across workers when compiled with `--threads:on`.

import reader/stream
export stream
import reader/parallel
export parallel

runnableExamples:
  let book = openReader("examples/files/data.xlsx")
  for row in book.sheet(0).rows:
    for cell in row.cells:
      if not cell.isEmpty:
        discard cell.value

  # Use `ssmLazy` or `ssmMmap` when sharedStrings should not be kept in memory.
  let lazy = openReader("examples/files/data.xlsx",
                        XlsxReaderOptions(sharedStrings: ssmLazy))
  for row in lazy.sheet(0).rows:
    discard row.number

  # Styled numeric cells are returned as dates. Conversion is always UTC,
  # whether the source is a serial number or an ISO `t="d"` value.
  let dates = openReader("examples/files/data.xlsx")
  for row in dates.sheet(0).rows:
    let cell = row.cells[0]
    if cell.kind == sctDate:
      discard cell.dateTimeValue
      discard cell.timeValue

  # Formula metadata is available without evaluating the formula. Shared
  # formulas are already expanded for the cell being read.
  let formulas = openReader("examples/files/data.xlsx")
  for row in formulas.sheet(0).rows:
    for cell in row.cells:
      if cell.hasFormula:
        discard cell.formula
        discard cell.formulaType
        discard cell.formulaRef
        discard cell.sharedIndex
        discard cell.cachedValue

  # Structural metadata does not require loading the worksheet cells.
  let structured = openReader("examples/files/data.xlsx")
  for sheet in structured.sheets:
    discard sheet.visibility
    discard sheet.dimension
    discard sheet.mergedCells
    discard sheet.columns
    discard sheet.views
    discard sheet.autoFilter
    discard sheet.definedNamesFor
  for row in structured.sheet(0).rows:
    discard row.hidden
    discard row.outlineLevel

  book.close()
  lazy.close()
  dates.close()
  formulas.close()
  structured.close()

  # Whole worksheets can be read in parallel; each worker owns its reader.
  for item in summarizeSheetsParallel("examples/files/data.xlsx",
                                      defaultReaderOptions(), 2):
    echo item.name, ": ", item.rows, " rows"
