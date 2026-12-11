#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Cell values for the v2 API.
##
## `Value` is a small variant that holds what a cell can contain: empty, a
## number, text, a boolean, a date/time (stored as an Excel serial with a date
## number format) or an Excel error. Conversions to and from the primitive Nim
## types are provided so the facade can accept `string`, numbers, `bool` and
## `DateTime` directly.

import std/[math, options, strutils, times]

type
  XlsxValueKind* = enum
    ## What a `Value` holds.
    xvkEmpty
    xvkNumber
    xvkText
    xvkBoolean
    xvkDate
    xvkError

  Value* = object
    ## One cell value.
    ##
    ## A plain object (not a variant) so it composes with converters and
    ## `varargs` without hitting a Nim codegen bug that a `case` object with
    ## converters triggers. `kind` selects which field is meaningful.
    kind*: XlsxValueKind
    number*: float
      ## Numeric value, or the Excel serial for a date.
    text*: string
      ## Text value, or the error literal for `xvkError`.
    boolean*: bool
      ## Boolean value.

const
  XlsxEpoch1900* = 25569.0
    ## Days between the Excel 1900 serial epoch and 1970-01-01, for 1900 system.

proc emptyValue*(): Value {.inline.} =
  ## The empty value.
  Value(kind: xvkEmpty)

proc numberValue*(value: float): Value {.inline.} =
  ## A numeric value.
  Value(kind: xvkNumber, number: value)

proc textValue*(value: string): Value {.inline.} =
  ## A text value.
  Value(kind: xvkText, text: value)

proc boolValue*(value: bool): Value {.inline.} =
  ## A boolean value.
  Value(kind: xvkBoolean, boolean: value)

proc errorValue*(text: string): Value {.inline.} =
  ## An Excel error value (`#DIV/0!`, ...).
  Value(kind: xvkError, text: text)

proc dateValue*(value: DateTime): Value =
  ## A date/time value stored as its Excel serial (1900 system, UTC).
  let unix = value.toTime.toUnixFloat
  Value(kind: xvkDate, number: unix / 86400.0 + XlsxEpoch1900)

proc isEmpty*(v: Value): bool {.inline.} =
  ## Whether the value is empty.
  v.kind == xvkEmpty

proc isNumber*(v: Value): bool {.inline.} =
  ## Whether the value is numeric (including dates).
  v.kind in {xvkNumber, xvkDate}

proc isDate*(v: Value): bool {.inline.} =
  ## Whether the value is a date serial.
  v.kind == xvkDate

proc isText*(v: Value): bool {.inline.} =
  ## Whether the value is text.
  v.kind == xvkText

proc isBoolean*(v: Value): bool {.inline.} =
  ## Whether the value is a boolean.
  v.kind == xvkBoolean

proc isError*(v: Value): bool {.inline.} =
  ## Whether the value is an Excel error.
  v.kind == xvkError

proc asFloat*(v: Value): float =
  ## Numeric value; `0` for empty, `1`/`0` for booleans, parsed for numeric text.
  case v.kind
  of xvkNumber, xvkDate: v.number
  of xvkBoolean: (if v.boolean: 1.0 else: 0.0)
  of xvkText:
    try: parseFloat(v.text.strip) except ValueError: 0.0
  else: 0.0

proc asInt*(v: Value): int =
  ## `asFloat` rounded to the nearest integer.
  int(round(v.asFloat))

proc asString*(v: Value): string =
  ## Text representation of the value (empty for non-text values).
  case v.kind
  of xvkText: v.text
  of xvkError: v.text
  of xvkBoolean: (if v.boolean: "TRUE" else: "FALSE")
  of xvkNumber:
    if v.number == v.number.trunc and abs(v.number) < 1e15:
      $v.number.int64
    else:
      $v.number
  of xvkDate: $v.number
  of xvkEmpty: ""

proc asBool*(v: Value): bool =
  ## Boolean representation (`0`/empty false, numeric nonzero true).
  case v.kind
  of xvkBoolean: v.boolean
  of xvkNumber, xvkDate: v.number != 0
  of xvkText: v.text.toUpperAscii == "TRUE"
  else: false

proc asDateTime*(v: Value): Option[DateTime] =
  ## Convert a date serial (1900 system, UTC) to `DateTime`.
  ##
  ## Excel treats 1900 as a leap year (serial 60 is the fictitious 1900-02-29),
  ## so serials below 60 are shifted one day to match Excel's calendar.
  if v.kind notin {xvkDate, xvkNumber}:
    return none(DateTime)
  var serial = v.number
  if serial < 60:
    serial += 1.0
  let unix = (serial - XlsxEpoch1900) * 86400.0
  some(fromUnix(unix.int64).utc)

converter toValue*(v: string): Value {.inline.} = textValue(v)
converter toValue*(v: bool): Value {.inline.} = boolValue(v)
# Concrete numeric overloads instead of `SomeInteger`/`SomeFloat`: a typeclass
# converter combined with `varargs` triggers a Nim codegen bug when the same
# varargs proc is called more than once.
converter toValue*(v: int): Value {.inline.} = numberValue(v.float)
converter toValue*(v: int64): Value {.inline.} = numberValue(v.float)
converter toValue*(v: float): Value {.inline.} = numberValue(v)
converter toValue*(v: float32): Value {.inline.} = numberValue(v.float)
converter toValue*(v: DateTime): Value {.inline.} = dateValue(v)
