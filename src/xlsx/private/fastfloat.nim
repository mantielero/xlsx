#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Internal decimal-to-float parser used by the streaming reader.
##
## The fast path is Clinger's exact conversion for short decimal fractions;
## the general path follows the Eisel-Lemire algorithm as implemented in
## `fast_float` (Apache-2.0, https://github.com/fastfloat/fast_float). The
## 128-bit power table is regenerated from the same public table and is kept in
## `fastfloat_table.nim`. Inputs outside the proven fast paths fall back to the
## standard library parser, which uses the platform `strtod`.

import std/strutils

include fastfloat_table

const
  MantissaBits = 52
  MinimumExponent = -1023
  InfinitePower = 2047
  SmallestPowerOfFive = -342
  LargestPowerOfFive = 308
  MinRoundToEven = -4
  MaxRoundToEven = 23
  MaxSignificantDigits = 19
  MaxExponentDigits = 1_000_000

  PowersOfTen: array[0..22, float64] = [
    1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11,
    1e12, 1e13, 1e14, 1e15, 1e16, 1e17, 1e18, 1e19, 1e20, 1e21, 1e22
  ]

  # Largest integer v such that 5^i * v <= 2^53.
  MaxMantissaFast: array[0..22, uint64] = [
    0x0020000000000000'u64, 0x0006666666666666'u64,
    0x000147ae147ae147'u64, 0x00004189374bc6a7'u64,
    0x00000d1b71758e21'u64, 0x0000029f16b11c6d'u64,
    0x0000008637bd05af'u64, 0x0000001ad7f29abc'u64,
    0x000000055e63b88c'u64, 0x0000000112e0be82'u64,
    0x0000000036f9bfb3'u64, 0x000000000afebff0'u64,
    0x000000000232f330'u64, 0x0000000000709709'u64,
    0x000000000016849b'u64, 0x00000000000480eb'u64,
    0x000000000000e695'u64, 0x0000000000002e1d'u64,
    0x0000000000000939'u64, 0x00000000000001d8'u64,
    0x000000000000005e'u64, 0x0000000000000012'u64,
    0x0000000000000003'u64
  ]

type
  AdjustedMantissa = object
    mantissa: uint64
    power2: int32

proc countLeadingZeroes(value: uint64): int =
  ## Portable equivalent of `__builtin_clzll`.
  if value == 0'u64:
    return 64
  var
    v = value
    n = 0
  if (v and 0xffffffff00000000'u64) != 0'u64:
    v = v shr 32
    n += 32
  if (v and 0xffff0000'u64) != 0'u64:
    v = v shr 16
    n += 16
  if (v and 0xff00'u64) != 0'u64:
    v = v shr 8
    n += 8
  if (v and 0xf0'u64) != 0'u64:
    v = v shr 4
    n += 4
  if (v and 0xc'u64) != 0'u64:
    v = v shr 2
    n += 2
  if (v and 0x2'u64) != 0'u64:
    inc n
  63 - n

proc multiply64(a, b: uint64): tuple[low, high: uint64] =
  ## Full 64x64 -> 128 bit multiplication using portable 32-bit limbs.
  let
    a0 = a and 0xffffffff'u64
    a1 = a shr 32
    b0 = b and 0xffffffff'u64
    b1 = b shr 32
    p00 = a0 * b0
    p01 = a0 * b1
    p10 = a1 * b0
    p11 = a1 * b1
    middle = (p00 shr 32) + (p01 and 0xffffffff'u64) +
      (p10 and 0xffffffff'u64)
  result.low = (p00 and 0xffffffff'u64) or (middle shl 32)
  result.high = p11 + (p01 shr 32) + (p10 shr 32) + (middle shr 32)

proc powerOfTenExponent(q: int64): int =
  ## floor(log2(10^q)) + 63, computed without floating point.
  (217706'i64 * q + 134217728'i64) shr 16 - 2048 + 63

proc productApproximation(q: int64, w: uint64): tuple[low, high: uint64] =
  let index = int(q - SmallestPowerOfFive) * 2
  result = multiply64(w, PowerOfFive128[index])
  const precisionMask = 0xffffffffffffffff'u64 shr (MantissaBits + 3)
  if (result.high and precisionMask) == precisionMask:
    let extra = multiply64(w, PowerOfFive128[index + 1])
    let low = result.low + extra.high
    if extra.high > low:
      inc result.high
    result.low = low

proc computeFloat(q: int64, w: uint64): AdjustedMantissa =
  ## Eisel-Lemire conversion of `w * 10^q` to an adjusted binary mantissa.
  if w == 0'u64 or q < SmallestPowerOfFive:
    return AdjustedMantissa(mantissa: 0, power2: 0)
  if q > LargestPowerOfFive:
    return AdjustedMantissa(mantissa: 0, power2: InfinitePower)

  let lz = countLeadingZeroes(w)
  let shifted = w shl lz
  let product = productApproximation(q, shifted)
  let upperBit = int(product.high shr 63)
  let shift = upperBit + 64 - MantissaBits - 3
  var mantissa = product.high shr shift
  var power2 = int32(powerOfTenExponent(q) + upperBit - lz - MinimumExponent)

  if power2 <= 0:
    let subnormalShift = -power2 + 1
    if subnormalShift >= 64:
      return AdjustedMantissa(mantissa: 0, power2: 0)
    mantissa = mantissa shr subnormalShift
    mantissa += (mantissa and 1'u64)
    mantissa = mantissa shr 1
    power2 = if mantissa < (1'u64 shl MantissaBits): 0 else: 1
    return AdjustedMantissa(mantissa: mantissa, power2: power2)

  if product.low <= 1'u64 and q >= MinRoundToEven and q <= MaxRoundToEven and
     (mantissa and 3'u64) == 1'u64:
    if (mantissa shl shift) == product.high:
      mantissa = mantissa and not 1'u64

  mantissa += (mantissa and 1'u64)
  mantissa = mantissa shr 1
  if mantissa >= (2'u64 shl MantissaBits):
    mantissa = 1'u64 shl MantissaBits
    inc power2
  mantissa = mantissa and not (1'u64 shl MantissaBits)
  if power2 >= InfinitePower:
    return AdjustedMantissa(mantissa: 0, power2: InfinitePower)
  AdjustedMantissa(mantissa: mantissa, power2: power2)

proc toFloat(negative: bool, am: AdjustedMantissa): float64 =
  var word = am.mantissa or (uint64(am.power2) shl MantissaBits)
  if negative:
    word = word or (1'u64 shl 63)
  cast[float64](word)

proc clingerFastPath(mantissa: uint64, exponent: int, negative: bool,
                     value: var float64): bool {.inline.} =
  ## Exact conversion for short decimals when the system rounds to nearest.
  if exponent < -22 or exponent > 22:
    return false
  if exponent >= 0:
    if mantissa > MaxMantissaFast[exponent]:
      return false
    value = float64(mantissa) * PowersOfTen[exponent]
  else:
    if mantissa > (1'u64 shl (MantissaBits + 1)):
      return false
    value = float64(mantissa) / PowersOfTen[-exponent]
  if negative:
    value = -value
  true

proc fallbackParse(s: string, number: var float64): bool =
  try:
    number = parseFloat(s)
    result = true
  except ValueError:
    result = false

type
  ParsedDecimal = object
    mantissa: uint64
    exponent: int
    negative: bool
    tooManyDigits: bool

proc parseDecimal(s: string, parsed: var ParsedDecimal): bool {.inline.} =
  ## Parse a decimal number in a single pass. Returns `false` for any form
  ## that needs the standard library parser (signs alone, `inf`, `nan`, ...).
  if s.len == 0:
    return false
  parsed.mantissa = 0'u64
  parsed.exponent = 0
  parsed.negative = s[0] == '-'
  parsed.tooManyDigits = false
  var i = 0
  if s[i] == '+' or s[i] == '-':
    inc i
  if i >= s.len:
    return false

  var
    digits = 0
    afterDot = false
    significant = false
    sawDigit = false
  while i < s.len:
    let c = s[i]
    if c == '.':
      if afterDot:
        return false
      afterDot = true
      inc i
      continue
    if c < '0' or c > '9':
      break
    sawDigit = true
    let digit = uint64(ord(c) - ord('0'))
    if afterDot:
      dec parsed.exponent
    if significant or digit != 0'u64:
      significant = true
      if digits < MaxSignificantDigits:
        parsed.mantissa = parsed.mantissa * 10'u64 + digit
        inc digits
      else:
        # The standard parser validates the whole string and handles more than
        # 19 significant digits exactly; keep that rare work off this loop.
        parsed.tooManyDigits = true
        return true
    inc i

  if not sawDigit:
    return false

  if i < s.len and (s[i] == 'e' or s[i] == 'E'):
    inc i
    var negativeExponent = false
    if i < s.len and (s[i] == '+' or s[i] == '-'):
      negativeExponent = s[i] == '-'
      inc i
    if i >= s.len or s[i] < '0' or s[i] > '9':
      return false
    var written = 0
    while i < s.len and s[i] >= '0' and s[i] <= '9':
      if written >= MaxExponentDigits:
        return false
      written = written * 10 + ord(s[i]) - ord('0')
      inc i
    if negativeExponent:
      dec parsed.exponent, written
    else:
      inc parsed.exponent, written

  i == s.len

proc tryParseFloat*(s: string, number: var float64): bool =
  ## Parse a decimal floating point value without allocating.
  ##
  ## Returns `false` when `s` is not a complete decimal number. Non-decimal
  ## forms accepted by the standard library (`inf`, `nan`) and inputs with more
  ## than 19 significant digits are delegated to `strutils.parseFloat`.
  runnableExamples:
    var value: float64
    doAssert tryParseFloat("123.45", value)
    doAssert value == 123.45
    doAssert not tryParseFloat("1e", value)

  if s.len == 0:
    return false
  var parsed: ParsedDecimal
  if not parseDecimal(s, parsed):
    return fallbackParse(s, number)
  if parsed.mantissa == 0'u64:
    number = if parsed.negative: -0.0 else: 0.0
    return true
  if parsed.tooManyDigits:
    return fallbackParse(s, number)
  if clingerFastPath(parsed.mantissa, parsed.exponent, parsed.negative, number):
    return true
  let adjusted = computeFloat(int64(parsed.exponent), parsed.mantissa)
  if adjusted.power2 < 0:
    return fallbackParse(s, number)
  number = toFloat(parsed.negative, adjusted)
  true

proc parseFloatFast*(s: string): float64 {.inline.} =
  ## Parse `s` as a float, raising `ValueError` for invalid input.
  runnableExamples:
    doAssert parseFloatFast("0.125") == 0.125
  var value: float64
  if not tryParseFloat(s, value):
    raise newException(ValueError, "invalid float: " & s)
  value
