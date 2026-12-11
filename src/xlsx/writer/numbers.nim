#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Exact lexical formatting of XLSX numeric values.
##
## Floats use Nim's Dragonbox-based round-trip conversion through
## `std/formatfloat.addFloatRoundtrip`; it writes the shortest decimal that
## converts back to the same binary64 value and appends directly to the output
## buffer, without creating a temporary string. Integers are written with a
## fixed stack buffer, so the common case allocates no intermediate string.
## Non-finite floats are rejected because XLSX `<v>` elements cannot represent
## them.

import std/[formatfloat, math]
import ./limits

const
  MaxExactInteger* = 9007199254740992'u64
    ## Largest integer that binary64 can represent exactly (`2^53`).
  MaxExactIntegerDigits = "9007199254740992"

proc failNumber(message: string) {.noreturn.} =
  raise newException(XlsxWriteError, message)

proc magnitude(value: int64): uint64 {.inline.} =
  ## Absolute value of `value`, including `low(int64)`.
  if value >= 0'i64:
    uint64(value)
  else:
    uint64(-(value + 1'i64)) + 1'u64

proc appendInteger*(result: var string; value: int64) =
  ## Append the exact decimal representation of `value` to `result`.
  ##
  ## runnableExamples:
  ##   var text = ""
  ##   appendInteger(text, -42)
  ##   doAssert text == "-42"
  ##   text.setLen(0)
  ##   appendInteger(text, low(int64))
  ##   doAssert text == "-9223372036854775808"
  const DigitCount = 20
  var
    digits: array[DigitCount, char]
    pos = DigitCount
    remaining = magnitude(value)
  if remaining == 0'u64:
    dec pos
    digits[pos] = '0'
  else:
    while remaining > 0'u64:
      dec pos
      digits[pos] = char(ord('0') + int(remaining mod 10'u64))
      remaining = remaining div 10'u64
  if value < 0'i64:
    dec pos
    digits[pos] = '-'
  for i in pos ..< DigitCount:
    result.add(digits[i])

proc appendNumber*(result: var string; value: float) =
  ## Append the shortest round-trip representation of `value` to `result`.
  ##
  ## Raises `XlsxWriteError` for NaN and infinities.
  ##
  ## runnableExamples:
  ##   var text = ""
  ##   appendNumber(text, 0.1)
  ##   doAssert text == "0.1"
  case classify(value)
  of fcNan, fcInf, fcNegInf:
    failNumber("NaN and infinity are not valid XLSX numeric values")
  else:
    addFloatRoundtrip(result, value)

proc formatInteger*(value: int64): string =
  ## Return the exact decimal representation of `value`.
  ##
  ## runnableExamples:
  ##   doAssert formatInteger(42) == "42"
  appendInteger(result, value)

proc formatNumber*(value: float): string =
  ## Return the shortest round-trip representation of `value`.
  ##
  ## runnableExamples:
  ##   doAssert formatNumber(0.1) == "0.1"
  appendNumber(result, value)

proc exceedsExactInteger*(value: int64): bool {.inline.} =
  ## Whether `value` is outside the range that binary64 represents exactly.
  ##
  ## runnableExamples:
  ##   doAssert not exceedsExactInteger(MaxExactInteger.int64)
  ##   doAssert exceedsExactInteger(MaxExactInteger.int64 + 1)
  magnitude(value) > MaxExactInteger

proc exceedsExactInteger*(text: string): bool =
  ## Whether the decimal integer in `text` is outside exact binary64 range.
  ## The caller supplies a canonical signed decimal integer.
  ##
  ## runnableExamples:
  ##   doAssert not exceedsExactInteger("9007199254740992")
  ##   doAssert exceedsExactInteger("-9007199254740993")
  if text.len == 0:
    return false
  var start = 0
  if text[0] == '-':
    inc start
  while start + 1 < text.len and text[start] == '0':
    inc start
  let digits = text[start .. ^1]
  if digits.len < MaxExactIntegerDigits.len:
    false
  elif digits.len > MaxExactIntegerDigits.len:
    true
  else:
    digits > MaxExactIntegerDigits
