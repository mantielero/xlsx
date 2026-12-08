## Unit tests for Phase 7.4: formula tokenizer and AST.

import ../../src/xlsx/formula/parser

proc kinds(formula: string): seq[XlsxFormulaTokenKind] =
  for token in tokenizeFormula(formula):
    result.add token.kind

block: # numbers, strings, booleans, errors
  let tokens = tokenizeFormula("=1+2.5*3E2-\"a\"&TRUE&#REF!")
  doAssert tokens[0].kind == xftkNumber
  doAssert tokens[0].number == 1
  doAssert tokens[2].kind == xftkNumber
  doAssert tokens[2].number == 2.5
  doAssert tokens[4].number == 300
  doAssert tokens[6].kind == xftkString
  doAssert tokens[6].text == "a"
  doAssert tokens[8].kind == xftkBool
  doAssert tokens[8].boolean == true
  doAssert tokens[10].kind == xftkError
  doAssert tokens[10].text == "#REF!"

block: # escaped quote inside a string literal
  let tokens = tokenizeFormula("\"a\"\"b\"")
  doAssert tokens[0].kind == xftkString
  doAssert tokens[0].text == "a\"b"

block: # A1 references: cells, ranges, whole columns and rows
  let cell = tokenizeFormula("A1")
  doAssert cell[0].kind == xftkReference
  doAssert cell[0].reference.kind == xfrCell
  doAssert cell[0].reference.firstRow == 0
  doAssert cell[0].reference.firstCol == 0

  let range = tokenizeFormula("A1:B2")
  doAssert range[0].reference.kind == xfrCellRange
  doAssert range[0].reference.lastRow == 1
  doAssert range[0].reference.lastCol == 1

  let cols = tokenizeFormula("A:C")
  doAssert cols[0].reference.kind == xfrColRange

  let rows = tokenizeFormula("1:3")
  doAssert rows[0].reference.kind == xfrRowRange
  doAssert rows[0].reference.firstRow == 0

block: # absolute markers
  let r = tokenizeFormula("$A$1")
  doAssert r[0].reference.absFirstCol
  doAssert r[0].reference.absFirstRow

block: # sheet qualifiers, 3D spans and external workbooks
  let sheet = tokenizeFormula("Sheet1!A1")
  doAssert sheet[0].reference.sheet == "Sheet1"
  doAssert sheet[0].reference.firstRow == 0

  let quoted = tokenizeFormula("'My Sheet'!A1")
  doAssert quoted[0].reference.sheet == "My Sheet"

  let threed = tokenizeFormula("Sheet1:Sheet3!A1")
  doAssert threed[0].reference.sheetFirst == "Sheet1"
  doAssert threed[0].reference.sheetLast == "Sheet3"

  let external = tokenizeFormula("[Book.xlsx]Sheet1!A1")
  doAssert external[0].reference.externalBook == "Book.xlsx"
  doAssert external[0].reference.sheet == "Sheet1"

  let externalIdx = tokenizeFormula("[1]Sheet1!A1")
  doAssert externalIdx[0].reference.externalBook == "1"

block: # R1C1 references
  let absolute = tokenizeFormula("R1C1")
  doAssert absolute[0].reference.kind == xfrR1C1
  doAssert absolute[0].reference.r1c1Row.isAbsolute
  doAssert absolute[0].reference.r1c1Row.value == 1
  doAssert absolute[0].reference.r1c1Col.value == 1

  let relative = tokenizeFormula("R[1]C[-1]")
  doAssert not relative[0].reference.r1c1Row.isAbsolute
  doAssert relative[0].reference.r1c1Row.value == 1
  doAssert relative[0].reference.r1c1Col.isAbsolute == false
  doAssert relative[0].reference.r1c1Col.value == -1

block: # structured references
  let simple = tokenizeFormula("Table1[Column]")
  doAssert simple[0].kind == xftkReference
  doAssert simple[0].reference.kind == xfrStructured
  doAssert simple[0].reference.table == "Table1"
  doAssert simple[0].reference.columns == @["Column"]

  let multi = tokenizeFormula("Sales[[Amount]]")
  doAssert multi[0].reference.table == "Sales"
  doAssert "Amount" in multi[0].reference.columns

block: # identifiers and function calls
  let tokens = tokenizeFormula("SUM(A1:A3)")
  doAssert tokens[0].kind == xftkIdentifier
  doAssert tokens[0].text == "SUM"
  doAssert tokens[1].kind == xftkOpenParen
  doAssert tokens[3].kind == xftkCloseParen

block: # AST: operator precedence and associativity
  let root = parseFormula("1+2*3")
  doAssert root.kind == xfnBinary
  doAssert root.operator == "+"
  doAssert root.right.kind == xfnBinary
  doAssert root.right.operator == "*"

  let leftAssoc = parseFormula("1-2-3")
  doAssert leftAssoc.operator == "-"
  doAssert leftAssoc.left.kind == xfnBinary
  doAssert leftAssoc.left.operator == "-"

  let power = parseFormula("2^3^2")
  # Excel's `^` associates left; the tree groups the first `^` on the left.
  doAssert power.kind == xfnBinary
  doAssert power.operator == "^"

block: # AST: unary, percent, parentheses and functions
  let neg = parseFormula("-A1")
  doAssert neg.kind == xfnUnary
  doAssert neg.operator == "-"
  doAssert neg.operand.kind == xfnReference

  let pct = parseFormula("50%")
  doAssert pct.kind == xfnPostfix
  doAssert pct.operator == "%"

  let paren = parseFormula("(1+2)*3")
  doAssert paren.kind == xfnBinary
  doAssert paren.operator == "*"
  doAssert paren.left.kind == xfnParenthesized

  let call = parseFormula("SUM(A1,A2,A3)")
  doAssert call.kind == xfnFunction
  doAssert call.text == "SUM"
  doAssert call.args.len == 3

  let nested = parseFormula("IF(A1>0,SUM(B1:B9),0)")
  doAssert nested.kind == xfnFunction
  doAssert nested.args[0].kind == xfnBinary
  doAssert nested.args[1].kind == xfnFunction

block: # AST: array constants
  let arr = parseFormula("{1,2;3,4}")
  doAssert arr.kind == xfnArray
  doAssert arr.rows.len == 2
  doAssert arr.rows[0].len == 2
  doAssert arr.rows[1][1].number == 4

block: # space is the range-intersection operator between references
  let andFormula = parseFormula("A1:B1 D1:D9")
  doAssert andFormula.kind == xfnBinary
  doAssert andFormula.operator == " "
  doAssert andFormula.left.kind == xfnReference
  doAssert andFormula.right.kind == xfnReference
  # Whitespace inside a function call or between non-references is ignored.
  doAssert parseFormula("SUM( A1 , A2 )").kind == xfnFunction
  doAssert parseFormula("1 + 2").operator == "+"

block: # empty formula
  doAssert parseFormula("") == nil
  doAssert parseFormula("=") == nil

block: # errors carry a position
  var raised = false
  try:
    discard tokenizeFormula("\"unterminated")
  except XlsxFormulaError as e:
    raised = true
    doAssert e.position == 0
  doAssert raised

  raised = false
  try:
    discard parseFormula("1+")
  except XlsxFormulaError:
    raised = true
  doAssert raised

  raised = false
  try:
    discard parseFormula("(1+2")
  except XlsxFormulaError:
    raised = true
  doAssert raised

  raised = false
  try:
    discard parseFormula("SUM(1,2")
  except XlsxFormulaError:
    raised = true
  doAssert raised

echo "tformulaparser: ok"
