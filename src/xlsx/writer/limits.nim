#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Validation of Excel workbook and worksheet limits.
##
## The streaming writer calls these checks before emitting a cell or a sheet
## name. They are public so other writers can share the same rules. Character
## counts use Unicode code points, not UTF-8 bytes, so a cell containing 32,767
## non-ASCII characters is accepted just like 32,767 ASCII characters.

import std/[sets, unicode]

const
  MaxExcelRows* = 1_048_576
    ## Maximum number of rows in one worksheet.
  MaxExcelColumns* = 16_384
    ## Maximum number of columns in one worksheet (`XFD`).
  MaxExcelCellCharacters* = 32_767
    ## Maximum number of characters stored in one cell.
  MaxExcelSheetNameLength* = 31
    ## Maximum number of characters in a worksheet name.
  ForbiddenSheetNameCharacters* = {'[', ']', ':', '*', '?', '/', '\\'}
    ## Characters that Excel does not allow in a worksheet name.

type
  XlsxWriteError* = object of CatchableError
    ## Raised when a workbook would exceed Excel's limits or be invalid.

proc failLimit(message: string) {.noreturn.} =
  raise newException(XlsxWriteError, message)

proc validateExcelRow*(row: int) =
  ## Check that `row` is a valid one-based Excel row number.
  ##
  ## runnableExamples:
  ##   validateExcelRow(1)
  ##   validateExcelRow(1_048_576)
  if row < 1 or row > MaxExcelRows:
    failLimit("row number out of range: " & $row & "; Excel allows 1.." &
              $MaxExcelRows)

proc validateExcelColumn*(column: int) =
  ## Check that `column` is a valid one-based Excel column number.
  ##
  ## runnableExamples:
  ##   validateExcelColumn(1)
  ##   validateExcelColumn(16_384)
  if column < 1 or column > MaxExcelColumns:
    failLimit("column out of range: " & $column & "; Excel allows 1.." &
              $MaxExcelColumns)

proc validateExcelCoordinates*(row, column: int) =
  ## Check both coordinates of a cell.
  ##
  ## runnableExamples:
  ##   validateExcelCoordinates(1, 1)
  validateExcelRow(row)
  validateExcelColumn(column)

proc validateCellText*(value: string, location = "cell value") =
  ## Check that `value` fits in one Excel cell.
  ##
  ## `location` identifies the cell in the error message. The count is the
  ## number of Unicode code points, not the number of UTF-8 bytes.
  ##
  ## runnableExamples:
  ##   validateCellText("hello")
  ##   validateCellText("áéí", "cell A1")
  let length = value.runeLen
  if length > MaxExcelCellCharacters:
    failLimit(location & " has " & $length & " characters; Excel allows at most " &
              $MaxExcelCellCharacters)

proc validateSheetName*(name: string) =
  ## Check that `name` is a valid Excel worksheet name.
  ##
  ## runnableExamples:
  ##   validateSheetName("Revenue 2026")
  if name.len == 0:
    failLimit("sheet name cannot be empty")
  let length = name.runeLen
  if length > MaxExcelSheetNameLength:
    failLimit("sheet name has " & $length & " characters; Excel allows at most " &
              $MaxExcelSheetNameLength & ": " & name)
  for c in name:
    if c in ForbiddenSheetNameCharacters:
      failLimit("sheet name contains forbidden character '" & c & "': " & name)

proc validateSheetNames*(names: openArray[string]) =
  ## Check every name in `names` and reject case-insensitive duplicates.
  ##
  ## runnableExamples:
  ##   validateSheetNames(@["Summary", "details"])
  var seen = initHashSet[string]()
  for name in names:
    validateSheetName(name)
    let key = toLower(name)
    if key in seen:
      failLimit("duplicate sheet name (case-insensitive): " & name)
    seen.incl key
