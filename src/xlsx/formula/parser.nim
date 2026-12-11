#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Formula tokenizer and AST for A1, R1C1, 3D and structured references.
##
## `tokenizeFormula` splits formula text into typed tokens; `parseFormula`
## builds a small expression tree from them. Both work on text and build no
## workbook model.
##
## The tokenizer recognises:
## - numbers (integers, decimals, exponents), string literals (`"..."`, `""`
##   escapes), booleans (`TRUE`/`FALSE`) and error literals (`#REF!`, ...);
## - A1 references including cell ranges, whole-column (`A:C`) and whole-row
##   (`1:3`) ranges, with `$` markers;
## - sheet qualifiers (`Sheet1!A1`, `'My Sheet'!A1`), 3D spans
##   (`Sheet1:Sheet2!A1`) and external workbooks (`[Book.xlsx]Sheet1!A1`,
##   `[1]Sheet1!A1`, also quoted `'[Book.xlsx]Sheet'!A1`);
## - R1C1 references (`R1C1`, `R[1]C[-1]`) as stored in the file;
## - structured table references (`Table1[Column]`, `Table1[[#Headers]]`).
##
## The parser applies Excel operator precedence. Commas are treated as function
## argument separators (and array-constant column separators); the reference
## union-by-comma and space-intersection operators are not modelled. See
## `docs/DECISIONS.md` for this limitation.

import std/[strutils]

type
  XlsxFormulaError* = object of CatchableError
    ## Raised when formula text cannot be tokenized or parsed.
    position*: int
      ## Zero-based offset in the formula where the error was detected.

  XlsxFormulaTokenKind* = enum
    ## Kind of one token produced by `tokenizeFormula`.
    xftkNumber
    xftkString
    xftkBool
    xftkError
    xftkReference
    xftkIdentifier
      ## Defined name or function name; a function is followed by `(`.
    xftkOperator
    xftkOpenParen
    xftkCloseParen
    xftkComma
    xftkSemicolon
    xftkOpenBrace
    xftkCloseBrace
    xftkEnd

  XlsxR1C1Part* = object
    ## One axis of an R1C1 reference.
    isAbsolute*: bool
      ## True for `R5` (row 5); false for `R[5]` (offset 5).
    value*: int
      ## Row/column number when absolute, or offset when relative.

  XlsxFormulaRefKind* = enum
    ## Shape of a reference token.
    xfrCell
    xfrCellRange
    xfrColRange
      ## Whole columns, e.g. `A:C`.
    xfrRowRange
      ## Whole rows, e.g. `1:3`.
    xfrR1C1
    xfrStructured
      ## Structured table reference, e.g. `Table1[Column]`.

  XlsxFormulaReference* = object
    ## Parsed reference carried by an `xftkReference` token.
    kind*: XlsxFormulaRefKind
    text*: string
      ## Exact source text of the reference.
    externalBook*: string
      ## External workbook name or index (`Book.xlsx`, `1`), or `""`.
    sheet*: string
      ## Single sheet qualifier, or `""`.
    sheetFirst*: string
      ## First sheet of a 3D span, or `""`.
    sheetLast*: string
      ## Last sheet of a 3D span, or `""`.
    firstRow*: int
      ## Zero-based first row, or -1 for whole-column ranges.
    firstCol*: int
      ## Zero-based first column, or -1 for whole-row ranges.
    lastRow*: int
      ## Zero-based last row, or -1 for whole-column ranges.
    lastCol*: int
      ## Zero-based last column, or -1 for whole-row ranges.
    absFirstRow*: bool
    absFirstCol*: bool
    absLastRow*: bool
    absLastCol*: bool
    r1c1Row*: XlsxR1C1Part
    r1c1Col*: XlsxR1C1Part
    table*: string
      ## Table name of a structured reference, or `""`.
    columns*: seq[string]
      ## Interpreted column specifiers of a structured reference.

  XlsxFormulaToken* = object
    ## One token produced by `tokenizeFormula`.
    kind*: XlsxFormulaTokenKind
    text*: string
      ## Source text of the token.
    position*: int
      ## Zero-based offset in the formula.
    number*: float
      ## Numeric value when `kind` is `xftkNumber`.
    boolean*: bool
      ## Value when `kind` is `xftkBool`.
    reference*: XlsxFormulaReference
      ## Parsed reference when `kind` is `xftkReference`.

  XlsxFormulaNodeKind* = enum
    ## Kind of node in the formula AST.
    xfnNumber
    xfnString
    xfnBool
    xfnError
    xfnReference
    xfnName
    xfnFunction
    xfnUnary
    xfnPostfix
    xfnBinary
    xfnParenthesized
    xfnArray

  XlsxFormulaNode* = ref object
    ## One node of a parsed formula.
    kind*: XlsxFormulaNodeKind
    position*: int
    number*: float
      ## Value of an `xfnNumber` node.
    text*: string
      ## Text of a string, error or name node, or the function name.
    boolean*: bool
      ## Value of an `xfnBool` node.
    reference*: XlsxFormulaReference
      ## Reference of an `xfnReference` node.
    operator*: string
      ## Operator of `xfnUnary`/`xfnPostfix`/`xfnBinary`.
    operand*: XlsxFormulaNode
      ## Operand of a unary/postfix node or the body of a parenthesized node.
    left*, right*: XlsxFormulaNode
      ## Operands of a binary node.
    args*: seq[XlsxFormulaNode]
      ## Arguments of an `xfnFunction` node.
    rows*: seq[seq[XlsxFormulaNode]]
      ## Rows of an `xfnArray` node.

const
  MaxRows = 1_048_576
  MaxCols = 16_384

runnableExamples:
  let tokens = tokenizeFormula("SUM(A1:B2)")
  doAssert tokens[0].kind == xftkIdentifier
  doAssert tokens[0].text == "SUM"
  let root = parseFormula("1+2*A1")
  doAssert root.kind == xfnBinary
  doAssert root.operator == "+"

proc failFormula(message: string, position: int) {.noreturn.} =
  var error = newException(XlsxFormulaError, message & " at position " & $position)
  error.position = position
  raise error

proc isAsciiLetter(c: char): bool {.inline.} =
  (c >= 'A' and c <= 'Z') or (c >= 'a' and c <= 'z')

proc isAsciiDigit(c: char): bool {.inline.} =
  c >= '0' and c <= '9'

proc isNameStart(c: char): bool {.inline.} =
  isAsciiLetter(c) or c == '_' or c == '\\'

proc isNameChar(c: char): bool {.inline.} =
  isNameStart(c) or isAsciiDigit(c) or c == '.' or c == '?'

# ----------------------------------------------------------------------------
# Reference parsing
# ----------------------------------------------------------------------------

type
  Endpoint = object
    col, row: int
    absCol, absRow: bool

proc readQuotedSheet(s: string, start: int):
    tuple[ok: bool, next: int, name: string] =
  ## Read a `'...'` sheet name starting at `start` (a quote). Doubled quotes
  ## become one literal quote.
  var i = start + 1
  var name = ""
  while i < s.len:
    if s[i] == '\'':
      if i + 1 < s.len and s[i + 1] == '\'':
        name.add '\''
        i += 2
        continue
      return (true, i + 1, name)
    name.add s[i]
    inc i
  (false, start, "")

proc readBareSheet(s: string, start: int): tuple[next: int, name: string] =
  var i = start
  while i < s.len and (isNameChar(s[i]) and s[i] != '?'):
    inc i
  (i, s[start ..< i])

proc trySheetQualifier(s: string, start: int):
    tuple[ok: bool, next: int, first, last: string, threed: bool] =
  ## Parse `Sheet!`, `'Sheet'!`, `Sheet1:Sheet2!` or `'A':'B'!` at `start`.
  var
    i = start
    firstName = ""
    firstOk = false
  if i < s.len and s[i] == '\'':
    let q = readQuotedSheet(s, i)
    if not q.ok: return (false, start, "", "", false)
    firstName = q.name
    i = q.next
    firstOk = true
  else:
    let b = readBareSheet(s, i)
    if b.next == i: return (false, start, "", "", false)
    firstName = b.name
    i = b.next
    firstOk = true
  if not firstOk: return (false, start, "", "", false)
  if i < s.len and s[i] == ':':
    # Could be a 3D span, or a range inside the same sheet (e.g. `A1:B2`),
    # or a whole-column range. Only a following sheet name and `!` makes it 3D.
    let afterColon = i + 1
    var j = afterColon
    var lastName = ""
    var twoOk = false
    if j < s.len and s[j] == '\'':
      let q = readQuotedSheet(s, j)
      if q.ok:
        lastName = q.name
        j = q.next
        twoOk = true
    else:
      let b = readBareSheet(s, j)
      if b.next > j:
        lastName = b.name
        j = b.next
        twoOk = true
    if twoOk and j < s.len and s[j] == '!':
      return (true, j + 1, firstName, lastName, true)
    return (false, start, "", "", false)
  if i < s.len and s[i] == '!':
    return (true, i + 1, firstName, "", false)
  (false, start, "", "", false)

proc parseEndpoint(s: string, start: int):
    tuple[ok: bool, next: int, ep: Endpoint] =
  var i = start
  var firstDollar = false
  if i < s.len and s[i] == '$':
    firstDollar = true
    inc i
  let colStart = i
  var col = 0
  while i < s.len and isAsciiLetter(s[i]):
    col = col * 26 + (ord(s[i].toUpperAscii) - ord('A') + 1)
    inc i
  if i > colStart:
    var absRow = false
    if i < s.len and s[i] == '$':
      absRow = true
      inc i
    let rowStart = i
    var row = 0
    while i < s.len and isAsciiDigit(s[i]):
      row = row * 10 + (ord(s[i]) - ord('0'))
      inc i
    if i > rowStart:
      if col < 1 or col > MaxCols or row < 1 or row > MaxRows:
        return (false, start, Endpoint())
      return (true, i, Endpoint(col: col - 1, row: row - 1,
                                absCol: firstDollar, absRow: absRow))
    if absRow or col < 1 or col > MaxCols:
      return (false, start, Endpoint())
    return (true, i, Endpoint(col: col - 1, row: -1,
                              absCol: firstDollar, absRow: false))
  else:
    let absRow = firstDollar
    let rowStart = i
    var row = 0
    while i < s.len and isAsciiDigit(s[i]):
      row = row * 10 + (ord(s[i]) - ord('0'))
      inc i
    if i == rowStart or row < 1 or row > MaxRows:
      return (false, start, Endpoint())
    return (true, i, Endpoint(col: -1, row: row - 1,
                              absCol: false, absRow: absRow))

proc refBoundary(s: string, idx: int): bool =
  if idx >= s.len: return true
  let c = s[idx]
  if isNameChar(c): return false
  if c in {'(', '[', '{', '!'}: return false
  true

proc parseR1C1(s: string, start: int):
    tuple[ok: bool, next: int, row, col: XlsxR1C1Part] =
  var i = start
  if not (i < s.len and (s[i] == 'R' or s[i] == 'r')): return (false, start, XlsxR1C1Part(), XlsxR1C1Part())
  inc i
  var rowPart = XlsxR1C1Part()
  var rowOk = false
  if i < s.len and s[i] == '[':
    let close = s.find(']', i)
    if close < 0: return (false, start, XlsxR1C1Part(), XlsxR1C1Part())
    let text = s[i + 1 ..< close]
    if text.len == 0: return (false, start, XlsxR1C1Part(), XlsxR1C1Part())
    try:
      rowPart = XlsxR1C1Part(isAbsolute: false, value: parseInt(text))
      rowOk = true
    except ValueError:
      return (false, start, XlsxR1C1Part(), XlsxR1C1Part())
    i = close + 1
  elif i < s.len and isAsciiDigit(s[i]):
    var value = 0
    while i < s.len and isAsciiDigit(s[i]):
      value = value * 10 + (ord(s[i]) - ord('0'))
      inc i
    rowPart = XlsxR1C1Part(isAbsolute: true, value: value)
    rowOk = true
  if i < s.len and (s[i] == 'C' or s[i] == 'c'):
    var colPart = XlsxR1C1Part()
    var colOk = false
    inc i
    if i < s.len and s[i] == '[':
      let close = s.find(']', i)
      if close < 0: return (false, start, XlsxR1C1Part(), XlsxR1C1Part())
      let text = s[i + 1 ..< close]
      if text.len == 0: return (false, start, XlsxR1C1Part(), XlsxR1C1Part())
      try:
        colPart = XlsxR1C1Part(isAbsolute: false, value: parseInt(text))
        colOk = true
      except ValueError:
        return (false, start, XlsxR1C1Part(), XlsxR1C1Part())
      i = close + 1
    elif i < s.len and isAsciiDigit(s[i]):
      var value = 0
      while i < s.len and isAsciiDigit(s[i]):
        value = value * 10 + (ord(s[i]) - ord('0'))
        inc i
      colPart = XlsxR1C1Part(isAbsolute: true, value: value)
      colOk = true
    if rowOk and colOk and refBoundary(s, i):
      return (true, i, rowPart, colPart)
  (false, start, XlsxR1C1Part(), XlsxR1C1Part())

proc parseStructured(s: string, start: int):
    tuple[ok: bool, next: int, table: string, columns: seq[string]] =
  ## Parse `Table[...]` starting at the table identifier.
  var i = start
  while i < s.len and (isNameChar(s[i]) and s[i] != '?'):
    inc i
  let table = s[start ..< i]
  if table.len == 0 or i >= s.len or s[i] != '[':
    return (false, start, "", @[])
  var depth = 0
  var columns: seq[string] = @[]
  var current = ""
  let contentStart = i + 1
  var j = i
  while j < s.len:
    let c = s[j]
    if c == '[':
      inc depth
      if depth == 1:
        inc j
        continue
    elif c == ']':
      dec depth
      if depth == 0:
        if current.len > 0:
          columns.add current
        return (true, j + 1, table, columns)
      elif depth == 1:
        if current.len > 0:
          columns.add current
        current = ""
        inc j
        continue
    if depth >= 1 and c != '[':
      current.add c
    inc j
  discard contentStart
  (false, start, "", @[])

proc tryParseReference(s: string, start: int):
    tuple[ok: bool, next: int, value: XlsxFormulaReference] =
  var i = start
  var refv = XlsxFormulaReference()
  # Optional external workbook: leading `[...]`.
  if i < s.len and s[i] == '[':
    let close = s.find(']', i)
    if close < 0: return (false, start, XlsxFormulaReference())
    refv.externalBook = s[i + 1 ..< close]
    i = close + 1
    # After the book comes a sheet qualifier or the reference itself.
    let q = trySheetQualifier(s, i)
    if q.ok:
      if q.threed:
        refv.sheetFirst = q.first
        refv.sheetLast = q.last
      else:
        refv.sheet = q.first
      i = q.next
  else:
    let q = trySheetQualifier(s, i)
    if q.ok:
      if q.threed:
        refv.sheetFirst = q.first
        refv.sheetLast = q.last
      else:
        refv.sheet = q.first
      i = q.next
  # R1C1 reference. Try it before structured references so `R[1]C[-1]` is not
  # mistaken for a table named `R`.
  let rc = parseR1C1(s, i)
  if rc.ok and refv.externalBook.len == 0 and refv.sheet.len == 0 and
     refv.sheetFirst.len == 0:
    refv.kind = xfrR1C1
    refv.r1c1Row = rc.row
    refv.r1c1Col = rc.col
    refv.text = s[start ..< rc.next]
    return (true, rc.next, refv)
  # Structured reference (`Table[...]`).
  let st = parseStructured(s, i)
  if st.ok and refv.externalBook.len == 0 and refv.sheet.len == 0 and
     refv.sheetFirst.len == 0:
    refv.kind = xfrStructured
    refv.table = st.table
    refv.columns = st.columns
    if not refBoundary(s, st.next):
      return (false, start, XlsxFormulaReference())
    refv.text = s[start ..< st.next]
    return (true, st.next, refv)
  # A1 reference (optionally a range).
  let first = parseEndpoint(s, i)
  if not first.ok:
    return (false, start, XlsxFormulaReference())
  if first.next < s.len and s[first.next] == ':':
    let second = parseEndpoint(s, first.next + 1)
    if not second.ok:
      return (false, start, XlsxFormulaReference())
    let
      a = first.ep
      b = second.ep
    if a.row >= 0 and a.col >= 0 and b.row >= 0 and b.col >= 0:
      refv.kind = xfrCellRange
    elif a.row < 0 and b.row < 0 and a.col >= 0 and b.col >= 0:
      refv.kind = xfrColRange
    elif a.col < 0 and b.col < 0 and a.row >= 0 and b.row >= 0:
      refv.kind = xfrRowRange
    else:
      return (false, start, XlsxFormulaReference())
    if not refBoundary(s, second.next):
      return (false, start, XlsxFormulaReference())
    refv.firstRow = a.row
    refv.firstCol = a.col
    refv.absFirstRow = a.absRow
    refv.absFirstCol = a.absCol
    refv.lastRow = b.row
    refv.lastCol = b.col
    refv.absLastRow = b.absRow
    refv.absLastCol = b.absCol
    refv.text = s[start ..< second.next]
    return (true, second.next, refv)
  if first.ep.row < 0 or first.ep.col < 0:
    return (false, start, XlsxFormulaReference())
  if not refBoundary(s, first.next):
    return (false, start, XlsxFormulaReference())
  refv.kind = xfrCell
  refv.firstRow = first.ep.row
  refv.firstCol = first.ep.col
  refv.absFirstRow = first.ep.absRow
  refv.absFirstCol = first.ep.absCol
  refv.lastRow = first.ep.row
  refv.lastCol = first.ep.col
  refv.absLastRow = first.ep.absRow
  refv.absLastCol = first.ep.absCol
  refv.text = s[start ..< first.next]
  (true, first.next, refv)

# ----------------------------------------------------------------------------
# Tokenizer
# ----------------------------------------------------------------------------

proc tokenizeFormula*(formula: string): seq[XlsxFormulaToken] =
  ## Split `formula` into tokens.
  ##
  ## The result always ends with an `xftkEnd` token. A leading `=` is ignored.
  var i = 0
  if formula.len > 0 and formula[0] == '=':
    i = 1
  while i < formula.len:
    let c = formula[i]
    if c in {' ', '\t'}:
      # Whitespace is insignificant except between two references, where it is
      # the range-intersection operator (`A1:B1 D1:D9`).
      let position = i
      var j = i
      while j < formula.len and formula[j] in {' ', '\t'}:
        inc j
      let prevIsRef = result.len > 0 and result[^1].kind == xftkReference
      let nextIsRef = j < formula.len and
        (formula[j] in {'$', '\'', '['} or isNameStart(formula[j]) or
         isAsciiDigit(formula[j]))
      if prevIsRef and nextIsRef:
        let refTry = tryParseReference(formula, j)
        if refTry.ok:
          result.add XlsxFormulaToken(kind: xftkOperator, text: " ",
                                    position: position)
      i = j
      continue
    let position = i
    if c == '(':
      result.add XlsxFormulaToken(kind: xftkOpenParen, text: "(", position: position)
      inc i
      continue
    if c == ')':
      result.add XlsxFormulaToken(kind: xftkCloseParen, text: ")", position: position)
      inc i
      continue
    if c == ',':
      result.add XlsxFormulaToken(kind: xftkComma, text: ",", position: position)
      inc i
      continue
    if c == ';':
      result.add XlsxFormulaToken(kind: xftkSemicolon, text: ";", position: position)
      inc i
      continue
    if c == '{':
      result.add XlsxFormulaToken(kind: xftkOpenBrace, text: "{", position: position)
      inc i
      continue
    if c == '}':
      result.add XlsxFormulaToken(kind: xftkCloseBrace, text: "}", position: position)
      inc i
      continue
    if c == '"':
      var j = i + 1
      var text = ""
      var closed = false
      while j < formula.len:
        if formula[j] == '"':
          if j + 1 < formula.len and formula[j + 1] == '"':
            text.add '"'
            j += 2
            continue
          closed = true
          inc j
          break
        text.add formula[j]
        inc j
      if not closed:
        failFormula("unterminated string literal", position)
      result.add XlsxFormulaToken(kind: xftkString, text: text, position: position)
      i = j
      continue
    if c == '#':
      var j = i + 1
      while j < formula.len and
            (isAsciiLetter(formula[j]) or isAsciiDigit(formula[j]) or
             formula[j] in {'/', '!', '?', '_'}):
        inc j
      result.add XlsxFormulaToken(kind: xftkError, text: formula[i ..< j],
                                position: position)
      i = j
      continue
    # Operators (single and double character).
    if c in {'+', '-', '*', '/', '^', '&', '%', '=', '<', '>'}:
      var op = $c
      if (c == '<' or c == '>') and i + 1 < formula.len and
         (formula[i + 1] == '>' or formula[i + 1] == '=' or formula[i + 1] == '<'):
        op.add formula[i + 1]
        inc i
      result.add XlsxFormulaToken(kind: xftkOperator, text: op, position: position)
      inc i
      continue
    if c == '@':
      result.add XlsxFormulaToken(kind: xftkOperator, text: "@", position: position)
      inc i
      continue
    # Boolean literals.
    if isAsciiLetter(c):
      var j = i
      while j < formula.len and isAsciiLetter(formula[j]):
        inc j
      let word = formula[i ..< j].toUpperAscii
      if (word == "TRUE" or word == "FALSE") and refBoundary(formula, j):
        result.add XlsxFormulaToken(kind: xftkBool, text: formula[i ..< j],
                                  boolean: word == "TRUE", position: position)
        i = j
        continue
    # Numbers.
    if isAsciiDigit(c) or (c == '.' and i + 1 < formula.len and
                           isAsciiDigit(formula[i + 1])):
      # A leading digit may start a whole-row range (`1:3`).
      let refTry = tryParseReference(formula, i)
      if refTry.ok and refTry.value.kind == xfrRowRange:
        result.add XlsxFormulaToken(kind: xftkReference, text: refTry.value.text,
                                  position: position, reference: refTry.value)
        i = refTry.next
        continue
      var j = i
      while j < formula.len and isAsciiDigit(formula[j]):
        inc j
      if j < formula.len and formula[j] == '.':
        inc j
        while j < formula.len and isAsciiDigit(formula[j]):
          inc j
      if j < formula.len and (formula[j] == 'E' or formula[j] == 'e'):
        var k = j + 1
        if k < formula.len and (formula[k] == '+' or formula[k] == '-'):
          inc k
        if k < formula.len and isAsciiDigit(formula[k]):
          while k < formula.len and isAsciiDigit(formula[k]):
            inc k
          j = k
      let text = formula[i ..< j]
      var value = 0.0
      try:
        value = parseFloat(text)
      except ValueError:
        failFormula("invalid number: " & text, position)
      result.add XlsxFormulaToken(kind: xftkNumber, text: text,
                                number: value, position: position)
      i = j
      continue
    # Quoted sheet names and external workbooks.
    if c == '\'' or c == '[':
      let refTry = tryParseReference(formula, i)
      if refTry.ok:
        result.add XlsxFormulaToken(kind: xftkReference, text: refTry.value.text,
                                  position: position, reference: refTry.value)
        i = refTry.next
        continue
      failFormula("unexpected character '" & $c & "'", position)
    # References, then identifiers.
    if isNameStart(c) or c == '$':
      let refTry = tryParseReference(formula, i)
      if refTry.ok:
        result.add XlsxFormulaToken(kind: xftkReference, text: refTry.value.text,
                                  position: position, reference: refTry.value)
        i = refTry.next
        continue
      var j = i
      if formula[j] == '\\':
        inc j
      while j < formula.len and isNameChar(formula[j]) and formula[j] != '?':
        inc j
      if j == i:
        failFormula("unexpected character '" & $c & "'", position)
      result.add XlsxFormulaToken(kind: xftkIdentifier,
                                text: formula[i ..< j], position: position)
      i = j
      continue
    failFormula("unexpected character '" & $c & "'", position)
  result.add XlsxFormulaToken(kind: xftkEnd, text: "", position: formula.len)

# ----------------------------------------------------------------------------
# Parser
# ----------------------------------------------------------------------------

type
  Parser = object
    tokens: seq[XlsxFormulaToken]
    pos: int

proc current(p: Parser): XlsxFormulaToken {.inline.} =
  p.tokens[p.pos]

proc advance(p: var Parser): XlsxFormulaToken {.inline.} =
  result = p.tokens[p.pos]
  if p.pos < p.tokens.high:
    inc p.pos

proc precedenceOf(op: string): int =
  case op
  of "=", "<>", "<", ">", "<=", ">=": 1
  of "&": 2
  of "+", "-": 3
  of "*", "/": 4
  of "^": 5
  of " ": 6
    # Space is the range-intersection operator; it binds tighter than `^`.
  else: 0

proc isRightAssociative(op: string): bool =
  false

proc parseExpression(p: var Parser, minPrec: int): XlsxFormulaNode

proc parseArray(p: var Parser): XlsxFormulaNode =
  ## Parse `{...}` array constant. Rows are separated by `;`, columns by `,`.
  let open = p.advance()
  result = XlsxFormulaNode(kind: xfnArray, position: open.position)
  var row: seq[XlsxFormulaNode] = @[]
  while p.current().kind != xftkCloseBrace:
    if p.current().kind == xftkEnd:
      failFormula("unterminated array constant", open.position)
    let item = parseExpression(p, 1)
    row.add item
    if p.current().kind == xftkComma:
      discard p.advance()
    elif p.current().kind == xftkSemicolon:
      discard p.advance()
      result.rows.add row
      row = @[]
    elif p.current().kind != xftkCloseBrace:
      failFormula("expected ',' ';' or '}' in array constant",
                  p.current().position)
  discard p.advance() # close brace
  result.rows.add row

proc parsePrimary(p: var Parser): XlsxFormulaNode =
  let token = p.current()
  case token.kind
  of xftkNumber:
    discard p.advance()
    XlsxFormulaNode(kind: xfnNumber, position: token.position,
                  number: token.number, text: token.text)
  of xftkString:
    discard p.advance()
    XlsxFormulaNode(kind: xfnString, position: token.position, text: token.text)
  of xftkBool:
    discard p.advance()
    XlsxFormulaNode(kind: xfnBool, position: token.position,
                  boolean: token.boolean)
  of xftkError:
    discard p.advance()
    XlsxFormulaNode(kind: xfnError, position: token.position, text: token.text)
  of xftkReference:
    discard p.advance()
    XlsxFormulaNode(kind: xfnReference, position: token.position,
                  reference: token.reference)
  of xftkIdentifier:
    discard p.advance()
    if p.current().kind == xftkOpenParen:
      discard p.advance() # (
      var node = XlsxFormulaNode(kind: xfnFunction, position: token.position,
                               text: token.text)
      if p.current().kind != xftkCloseParen:
        while true:
          node.args.add parseExpression(p, 1)
          if p.current().kind == xftkComma:
            discard p.advance()
            continue
          break
      if p.current().kind != xftkCloseParen:
        failFormula("expected ')' after function arguments",
                    p.current().position)
      discard p.advance()
      node
    else:
      XlsxFormulaNode(kind: xfnName, position: token.position, text: token.text)
  of xftkOpenParen:
    discard p.advance()
    let inner = parseExpression(p, 1)
    if p.current().kind != xftkCloseParen:
      failFormula("expected ')'", token.position)
    discard p.advance()
    XlsxFormulaNode(kind: xfnParenthesized, position: token.position,
                  operand: inner)
  of xftkOpenBrace:
    parseArray(p)
  of xftkOperator:
    if token.text == "-" or token.text == "+" or token.text == "@":
      discard p.advance()
      let operand = parseExpression(p, 8)
      XlsxFormulaNode(kind: xfnUnary, position: token.position,
                    operator: token.text, operand: operand)
    else:
      failFormula("unexpected operator '" & token.text & "'", token.position)
  else:
    failFormula("unexpected token", token.position)

proc parseExpression(p: var Parser, minPrec: int): XlsxFormulaNode =
  result = parsePrimary(p)
  # Postfix percent binds tighter than binary operators.
  while p.current().kind == xftkOperator and p.current().text == "%":
    let op = p.advance()
    result = XlsxFormulaNode(kind: xfnPostfix, position: op.position,
                           operator: "%", operand: result)
  while p.current().kind == xftkOperator:
    let op = p.current()
    let prec = precedenceOf(op.text)
    if prec == 0 or prec < minPrec:
      break
    discard p.advance()
    let nextMin = if isRightAssociative(op.text): prec else: prec + 1
    let right = parseExpression(p, nextMin)
    result = XlsxFormulaNode(kind: xfnBinary, position: op.position,
                           operator: op.text, left: result, right: right)

proc parseFormula*(formula: string): XlsxFormulaNode =
  ## Parse `formula` into an expression tree.
  ##
  ## Returns `nil` for an empty formula. Raises `XlsxFormulaError` on invalid
  ## input.
  let tokens = tokenizeFormula(formula)
  if tokens.len == 1 and tokens[0].kind == xftkEnd:
    return nil
  var parser = Parser(tokens: tokens, pos: 0)
  result = parseExpression(parser, 1)
  if parser.current().kind != xftkEnd:
    failFormula("unexpected trailing tokens", parser.current().position)
