## Unit tests for the xlsx_calc formula evaluator.

import std/tables
import xlsx/formula/parser
import xlsx_calc

proc num(formula: string): float =
  let v = evaluateFormula(formula)
  doAssert v.kind == xvkNumber, formula & " -> " & $v.kind
  v.number

block: # arithmetic and precedence
  doAssert num("1+2*3") == 7
  doAssert num("(1+2)*3") == 9
  doAssert num("2^3^2") == 64    # left-associative like Excel
  doAssert num("-3+5") == 2
  doAssert num("50%") == 0.5
  doAssert num("10/4") == 2.5

block: # comparisons and text
  doAssert evaluateFormula("1<2").boolean
  doAssert evaluateFormula("2<=2").boolean
  doAssert evaluateFormula("2<>3").boolean
  doAssert evaluateFormula("\"a\"&\"b\"").text == "ab"
  doAssert evaluateFormula("\"a\"=\"A\"").boolean  # case-insensitive

block: # math functions
  doAssert num("SUM(1,2,3)") == 6
  doAssert num("AVERAGE(2,4,6)") == 4
  doAssert num("MIN(3,1,2)") == 1
  doAssert num("MAX(3,1,2)") == 3
  doAssert num("COUNT(1,\"a\",2)") == 2
  doAssert num("COUNTA(1,\"a\",2)") == 3
  doAssert num("ABS(-4)") == 4
  doAssert num("SQRT(9)") == 3
  doAssert num("ROUND(3.14159,2)") == 3.14
  doAssert num("INT(3.9)") == 3
  doAssert num("MOD(7,3)") == 1
  doAssert num("MOD(-7,3)") == 2   # Excel keeps the divisor's sign
  doAssert num("SIGN(-5)") == -1

block: # errors
  doAssert evaluateFormula("SQRT(-1)").errorKind == xcekNum
  doAssert evaluateFormula("1/0").errorKind == xcekDiv0
  doAssert evaluateFormula("NA()").errorKind == xcekNA
  doAssert evaluateFormula("UNKNOWNFN(1)").errorKind == xcekName
  doAssert evaluateFormula("1+").errorKind == xcekValue   # syntax error

block: # logic and text functions
  doAssert evaluateFormula("IF(2>1,\"yes\",\"no\")").text == "yes"
  doAssert evaluateFormula("IF(2<1,1,2)").number == 2
  doAssert evaluateFormula("AND(TRUE,1)").boolean
  doAssert evaluateFormula("OR(FALSE,0,TRUE)").boolean
  doAssert evaluateFormula("NOT(FALSE)").boolean
  doAssert evaluateFormula("LEN(\"hello\")").number == 5
  doAssert evaluateFormula("UPPER(\"ab\")").text == "AB"
  doAssert evaluateFormula("LOWER(\"AB\")").text == "ab"
  doAssert evaluateFormula("TRIM(\"  a  b  \")").text == "a b"
  doAssert evaluateFormula("CONCAT(\"a\",\"b\",\"c\")").text == "abc"
  doAssert evaluateFormula("IFERROR(1/0,42)").number == 42
  doAssert evaluateFormula("ISNUMBER(1)").boolean
  doAssert evaluateFormula("ISTEXT(\"a\")").boolean
  doAssert evaluateFormula("ISERROR(1/0)").boolean

block: # array constants flatten to their first element for scalar use
  doAssert evaluateFormula("{1,2;3,4}").kind == xvkArray
  doAssert evaluateFormula("SUM({1,2;3,4})").number == 10

block: # context resolution of cells, ranges and names
  var cells = initTable[string, float]()
  cells["A1"] = 10
  cells["A2"] = 20
  cells["A3"] = 30
  var ctx = defaultContext()
  ctx.currentSheet = "Sheet1"
  ctx.resolveCell = proc(sheet: string, row, col: int): XlsxValue =
    if sheet != "Sheet1": return xlError(xcekRef)
    let key = $char(ord('A') + col) & $(row + 1)
    if key in cells: xlNumber(cells[key]) else: xlEmpty()
  ctx.resolveRange = proc(reference: XlsxFormulaReference): XlsxValue =
    var rows: seq[seq[XlsxValue]]
    for r in reference.firstRow .. reference.lastRow:
      var row: seq[XlsxValue]
      for c in reference.firstCol .. reference.lastCol:
        let key = $char(ord('A') + c) & $(r + 1)
        row.add(if key in cells: xlNumber(cells[key]) else: xlEmpty())
      rows.add row
    xlArray(rows)

  doAssert evaluateFormula("A1+A2", ctx).number == 30
  doAssert evaluateFormula("SUM(A1:A3)", ctx).number == 60
  doAssert evaluateFormula("A1*2", ctx).number == 20

  ctx.resolveName = proc(name: string): XlsxValue =
    if name == "Rate": xlNumber(0.05) else: xlError(xcekName)
  doAssert evaluateFormula("Rate*100", ctx).number == 5

block: # default context leaves references unresolved
  doAssert evaluateFormula("A1").errorKind == xcekRef

echo "teval: ok"
