#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Values, error codes and coercions for the `xlsx_calc` formula evaluator.
##
## The evaluator works on `XlsxValue`: empty, number, string, boolean, error or a
## two-dimensional array of values (a range or an array constant). Coercion
## follows Excel's rules closely enough for the supported function set: booleans
## coerce to 1/0 in arithmetic, numeric text coerces to a number, and errors
## propagate.

import std/[math, options, strutils]

type
  XlsxCalcErrorKind* = enum
    ## Excel error values the evaluator can produce.
    xcekValue
      ## `#VALUE!`
    xcekRef
      ## `#REF!`
    xcekDiv0
      ## `#DIV/0!`
    xcekName
      ## `#NAME?`
    xcekNum
      ## `#NUM!`
    xcekNA
      ## `#N/A`
    xcekNull
      ## `#NULL!`

  XlsxValueKind* = enum
    ## Kind of an evaluated value.
    xvkEmpty
    xvkNumber
    xvkString
    xvkBoolean
    xvkError
    xvkArray

  XlsxValue* = object
    ## One evaluated value.
    case kind*: XlsxValueKind
    of xvkNumber:
      number*: float
    of xvkString:
      text*: string
    of xvkBoolean:
      boolean*: bool
    of xvkError:
      errorKind*: XlsxCalcErrorKind
    of xvkArray:
      rows*: seq[seq[XlsxValue]]
    of xvkEmpty:
      discard

const
  XlsxCalcErrorText*: array[XlsxCalcErrorKind, string] = [
    "#VALUE!", "#REF!", "#DIV/0!", "#NAME?", "#NUM!", "#N/A", "#NULL!"]

runnableExamples:
  doAssert xlNumber(2).number == 2
  doAssert xlError(xcekDiv0).errorKind == xcekDiv0
  doAssert xlNumber(2) + xlNumber(3) == xlNumber(5)
  doAssert xlText("2").toNumber.isSome

proc xlEmpty*(): XlsxValue {.inline.} =
  ## The empty value (blank cell, blank argument).
  XlsxValue(kind: xvkEmpty)

proc xlNumber*(value: float): XlsxValue {.inline.} =
  ## A numeric value.
  XlsxValue(kind: xvkNumber, number: value)

proc xlText*(value: string): XlsxValue {.inline.} =
  ## A string value.
  XlsxValue(kind: xvkString, text: value)

proc xlBool*(value: bool): XlsxValue {.inline.} =
  ## A boolean value.
  XlsxValue(kind: xvkBoolean, boolean: value)

proc xlError*(kind: XlsxCalcErrorKind): XlsxValue {.inline.} =
  ## An error value.
  XlsxValue(kind: xvkError, errorKind: kind)

proc xlArray*(rows: seq[seq[XlsxValue]]): XlsxValue {.inline.} =
  ## An array value (a range or an array constant).
  XlsxValue(kind: xvkArray, rows: rows)

proc errorText*(kind: XlsxCalcErrorKind): string {.inline.} =
  ## Excel error text for `kind`.
  XlsxCalcErrorText[kind]

proc errorKindFromText*(text: string): Option[XlsxCalcErrorKind] =
  ## Parse an Excel error literal such as `#DIV/0!`.
  for kind in XlsxCalcErrorKind:
    if XlsxCalcErrorText[kind] == text:
      return some(kind)
  none(XlsxCalcErrorKind)

proc isError*(v: XlsxValue): bool {.inline.} =
  ## Whether `v` is an error value.
  v.kind == xvkError

proc isArray*(v: XlsxValue): bool {.inline.} =
  ## Whether `v` is an array value.
  v.kind == xvkArray

proc isBlank*(v: XlsxValue): bool {.inline.} =
  ## Whether `v` is the empty value.
  v.kind == xvkEmpty

proc toNumber*(v: XlsxValue): Option[float] =
  ## Coerce `v` to a number the way Excel does for arithmetic.
  ##
  ## Empty becomes 0, booleans become 1/0, and numeric text is parsed. Errors and
  ## non-numeric text return `none`.
  case v.kind
  of xvkNumber: some(v.number)
  of xvkBoolean: some(if v.boolean: 1.0 else: 0.0)
  of xvkEmpty: some(0.0)
  of xvkString:
    if v.text.len == 0:
      some(0.0)
    else:
      try:
        some(parseFloat(v.text.strip))
      except ValueError:
        none(float)
  else: none(float)

proc toText*(v: XlsxValue): string =
  ## Render `v` as the text Excel would show for `&` and `TEXT`-like use.
  case v.kind
  of xvkString:
    result = v.text
  of xvkNumber:
    if v.number == floor(v.number) and abs(v.number) < 1e15:
      result = $int64(v.number)
    else:
      result = $v.number
  of xvkBoolean:
    result = if v.boolean: "TRUE" else: "FALSE"
  of xvkEmpty:
    result = ""
  of xvkError:
    result = errorText(v.errorKind)
  of xvkArray:
    result = ""

proc toBool*(v: XlsxValue): Option[bool] =
  ## Coerce `v` to a boolean.
  case v.kind
  of xvkBoolean: some(v.boolean)
  of xvkNumber: some(v.number != 0)
  of xvkEmpty: some(false)
  of xvkString:
    case v.text.toUpperAscii
    of "TRUE": some(true)
    of "FALSE": some(false)
    else: none(bool)
  else: none(bool)

proc compare*(a, b: XlsxValue): int =
  ## Excel-style ordering: numbers compare numerically, text case-insensitively,
  ## and a short type ordering puts numbers below text below booleans.
  ## Empty sorts with 0 for numbers and with "" for text. Returns -1, 0 or 1.
  proc rank(v: XlsxValue): int =
    case v.kind
    of xvkNumber, xvkEmpty: 1
    of xvkString: 2
    of xvkBoolean: 3
    else: 4
  let
    ra = rank(a)
    rb = rank(b)
  if ra != rb:
    return system.cmp(ra, rb)
  case ra
  of 1:
    let
      na = a.toNumber.get(0)
      nb = b.toNumber.get(0)
    if na < nb: -1
    elif na > nb: 1
    else: 0
  of 2:
    let
      sa = a.toText.toLowerAscii
      sb = b.toText.toLowerAscii
    system.cmp(sa, sb)
  of 3:
    let
      ba = a.toBool.get(false)
      bb = b.toBool.get(false)
    system.cmp(ord(ba), ord(bb))
  else:
    system.cmp(ord(a.errorKind), ord(b.errorKind))

proc equals*(a, b: XlsxValue): bool =
  ## Excel `=` semantics (case-insensitive text equality).
  a.compare(b) == 0

proc `+`*(a, b: XlsxValue): XlsxValue =
  ## Numeric addition with Excel coercion and error propagation.
  if a.isError: return a
  if b.isError: return b
  let
    na = a.toNumber
    nb = b.toNumber
  if na.isNone or nb.isNone: return xlError(xcekValue)
  xlNumber(na.get + nb.get)

proc `-`*(a, b: XlsxValue): XlsxValue =
  ## Numeric subtraction with Excel coercion and error propagation.
  if a.isError: return a
  if b.isError: return b
  let
    na = a.toNumber
    nb = b.toNumber
  if na.isNone or nb.isNone: return xlError(xcekValue)
  xlNumber(na.get - nb.get)

proc `*`*(a, b: XlsxValue): XlsxValue =
  ## Numeric multiplication with Excel coercion and error propagation.
  if a.isError: return a
  if b.isError: return b
  let
    na = a.toNumber
    nb = b.toNumber
  if na.isNone or nb.isNone: return xlError(xcekValue)
  xlNumber(na.get * nb.get)

proc `/`*(a, b: XlsxValue): XlsxValue =
  ## Numeric division; `#DIV/0!` for a zero divisor.
  if a.isError: return a
  if b.isError: return b
  let
    na = a.toNumber
    nb = b.toNumber
  if na.isNone or nb.isNone: return xlError(xcekValue)
  if nb.get == 0: return xlError(xcekDiv0)
  xlNumber(na.get / nb.get)

proc `^`*(a, b: XlsxValue): XlsxValue =
  ## Power operator.
  if a.isError: return a
  if b.isError: return b
  let
    na = a.toNumber
    nb = b.toNumber
  if na.isNone or nb.isNone: return xlError(xcekValue)
  try:
    result = xlNumber(pow(na.get, nb.get))
    if result.number.classify in {fcNan, fcInf, fcNegInf}:
      return xlError(xcekNum)
  except ValueError, OverflowDefect:
    result = xlError(xcekNum)

proc negate*(a: XlsxValue): XlsxValue =
  ## Unary minus.
  if a.isError: return a
  let n = a.toNumber
  if n.isNone: return xlError(xcekValue)
  xlNumber(-n.get)

proc percent*(a: XlsxValue): XlsxValue =
  ## Postfix `%` (divide by 100).
  if a.isError: return a
  let n = a.toNumber
  if n.isNone: return xlError(xcekValue)
  xlNumber(n.get / 100)

proc concat*(a, b: XlsxValue): XlsxValue =
  ## `&` concatenation.
  if a.isError: return a
  if b.isError: return b
  xlText(a.toText & b.toText)
