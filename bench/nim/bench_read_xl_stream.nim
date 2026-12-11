## Read every cell of a workbook with the streaming reader.

import std/[cmdline, math, strutils]
import ../../src/xlsx/reader
when defined(xlsxProfile):
  import ../../src/xlsx/reader/stream as streamProfile

proc main() =
  if paramCount() != 1:
    raise newException(ValueError, "usage: bench_read_xl_stream FILE.xlsx")

  let reader = openReader(paramStr(1))
  var
    count: int64 = 0
    numberSum = 0.0
    textLength: int64 = 0
    errors = 0

  for sheet in reader.sheets:
    for row in sheet.rows:
      for cell in row.cells:
        if cell.isEmpty:
          continue
        inc count
        case cell.kind
        of sctNumber, sctDate:
          try:
            numberSum += parseFloat(cell.value)
          except ValueError:
            inc errors
            textLength += cell.value.len
        of sctBoolean:
          # Match editor checksum behavior loosely: booleans are not numeric sums.
          textLength += cell.value.len
        of sctError:
          inc errors
          textLength += cell.value.len
        else:
          textLength += cell.value.len

  reader.close()
  echo "count=", count, " number_sum=", numberSum.formatFloat(ffDecimal, 6),
    " text_length=", textLength, " errors=", errors
  when defined(xlsxProfile):
    echo streamProfile.xlsxProfileReport()

main()
