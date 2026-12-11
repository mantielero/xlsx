#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Cell coordinates and A1 conversions shared by every engine.
##
## Indices are zero-based here (the storage/legacy convention). The v2 facade
## exposes 1-based indices at its boundary and converts on the way in/out.

import std/strutils

type
  XlsxRC* = tuple[row: int, col: int]
    ## Represent a cell position (zero-based).

  XlsxRCRC* = tuple[first: XlsxRC, last: XlsxRC]
    ## Represent a range (zero-based, inclusive).

proc columnLetters*(col: int): string =
  ## Convert a zero-based column index to its A1 letters (`0` -> `A`).
  if col < 0:
    return ""
  var value = col
  while value >= 0:
    result.insert $(chr('A'.ord + value mod 26))
    value = value div 26 - 1

proc columnIndex*(letters: string): int =
  ## Convert A1 column letters to a zero-based index (`A` -> `0`).
  for c in letters:
    let upper = c.toUpperAscii
    if upper < 'A' or upper > 'Z':
      return -1
    result = result * 26 + (ord(upper) - ord('A') + 1)
  if letters.len == 0:
    return -1
  dec result

proc cellRef*(rc: XlsxRC): string =
  ## A1 reference for a zero-based position (`(0, 0)` -> `A1`).
  columnLetters(rc.col) & $(rc.row + 1)

proc rangeRef*(rcrc: XlsxRCRC): string =
  ## A1 reference for a zero-based range (`A1:C3`).
  cellRef(rcrc[0]) & ":" & cellRef(rcrc[1])
