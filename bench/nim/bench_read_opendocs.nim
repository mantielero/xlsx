## Read every cell of a workbook with nimbase/opendocs.

import std/[cmdline, math, strutils]
import opendocs/xlsx

proc main() =
  if paramCount() != 1:
    raise newException(ValueError, "usage: bench_read_opendocs FILE.xlsx")

  let f = openXlsx(paramStr(1))
  var
    count: int64 = 0
    numberSum = 0.0
    textLength: int64 = 0
    errors = 0

  for sheetName in getSheetList(f):
    for row in getRows(f, sheetName):
      for cell in row:
        if cell.len == 0:
          continue
        inc count
        try:
          numberSum += parseFloat(cell)
        except ValueError:
          textLength += cell.len

  echo "count=", count, " number_sum=", numberSum.formatFloat(ffDecimal, 6),
    " text_length=", textLength, " errors=", errors

main()
