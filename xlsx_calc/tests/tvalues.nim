## Unit tests for xlsx_calc value types and coercions.

import std/options
import xlsx_calc

block: # constructors and predicates
  doAssert xlNumber(2).kind == xvkNumber
  doAssert xlText("a").kind == xvkString
  doAssert xlBool(true).kind == xvkBoolean
  doAssert xlError(xcekDiv0).kind == xvkError
  doAssert xlEmpty().kind == xvkEmpty
  doAssert xlNumber(1).isError == false
  doAssert xlError(xcekRef).isError
  doAssert xlEmpty().isBlank

block: # error text round-trip
  for kind in XlsxCalcErrorKind:
    doAssert errorText(kind) == XlsxCalcErrorText[kind]
    doAssert errorKindFromText(errorText(kind)) == some(kind)
  doAssert errorKindFromText("#BOGUS").isNone

block: # numeric coercion
  doAssert xlNumber(2.5).toNumber == some(2.5)
  doAssert xlBool(true).toNumber == some(1.0)
  doAssert xlBool(false).toNumber == some(0.0)
  doAssert xlEmpty().toNumber == some(0.0)
  doAssert xlText("3.5").toNumber == some(3.5)
  doAssert xlText("abc").toNumber.isNone
  doAssert xlError(xcekValue).toNumber.isNone

block: # text and boolean coercion
  doAssert xlNumber(3).toText == "3"
  doAssert xlNumber(3.5).toText == "3.5"
  doAssert xlBool(true).toText == "TRUE"
  doAssert xlEmpty().toText == ""
  doAssert xlText("TRUE").toBool == some(true)
  doAssert xlText("no").toBool.isNone

block: # arithmetic and error propagation
  doAssert (xlNumber(2) + xlNumber(3)).number == 5
  doAssert (xlNumber(2) - xlNumber(3)).number == -1
  doAssert (xlNumber(2) * xlNumber(3)).number == 6
  doAssert (xlNumber(7) / xlNumber(2)).number == 3.5
  doAssert (xlNumber(2) ^ xlNumber(3)).number == 8
  doAssert (xlNumber(1) / xlNumber(0)).errorKind == xcekDiv0
  doAssert (xlText("x") + xlNumber(1)).errorKind == xcekValue
  doAssert (xlError(xcekRef) + xlNumber(1)).errorKind == xcekRef

block: # unary, percent and concatenation
  doAssert negate(xlNumber(5)).number == -5
  doAssert percent(xlNumber(50)).number == 0.5
  doAssert concat(xlText("a"), xlNumber(2)).text == "a2"

block: # comparison is case-insensitive for text
  doAssert xlText("A").equals(xlText("a"))
  doAssert xlNumber(1).equals(xlNumber(1))
  doAssert xlText("a").compare(xlText("b")) < 0
  doAssert xlNumber(1).compare(xlNumber(2)) < 0
  doAssert xlNumber(2).compare(xlText("a")) < 0

echo "tvalues: ok"
