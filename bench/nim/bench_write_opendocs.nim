## Write one configurable dataset with nimbase/opendocs.

import std/[cmdline, strutils]
import opendocs/xlsx

const Cols = 10

proc colName(c: int): string =
  var n = c
  result = ""
  while n > 0:
    let r = (n - 1) mod 26
    result = char('A'.ord + r) & result
    n = (n - 1) div 26

proc main() =
  if paramCount() notIn {2, 3}:
    raise newException(ValueError,
      "usage: bench_write_opendocs numbers|strings|dates FILE.xlsx [ROWS]")
  let
    kind = paramStr(1)
    path = paramStr(2)
    rows = if paramCount() == 3: parseInt(paramStr(3)) else: 1_000_000

  var doc = newXlsxDoc()
  # newXlsxDoc() creates Sheet1.

  case kind
  of "numbers":
    for row in 1 .. rows:
      for col in 1 .. Cols:
        doc.setCellInt("Sheet1", colName(col) & $row, int64(row * Cols + col))
  of "strings":
    for row in 1 .. rows:
      for col in 1 .. Cols:
        doc.setCellStr("Sheet1", colName(col) & $row, "value-" & $row & "-" & $col)
  of "dates":
    for row in 1 .. rows:
      for col in 1 .. Cols:
        doc.setCellNum("Sheet1", colName(col) & $row,
          40000.0 + row.float + col.float / Cols.float)
  else:
    raise newException(ValueError, "unknown dataset: " & kind)

  saveXlsx(doc, path)

main()
