#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Formula evaluator for the `xlsx_calc` package.
##
## `evaluate` walks an `XlsxFormulaNode` produced by `xl/formula/parser` and
## returns an `XlsxValue`. Single-cell references and names are resolved through a
## caller-supplied `XlsxCalcContext`, so the evaluator is independent of where the
## values come from (a worksheet model, a table of constants, ...). Ranges and
## array constants evaluate to `xvkArray` values.
##
## This is a core function library, not a full Excel: it supports the common
## arithmetic/string/logic/math/statistics functions and array-aware `SUM`,
## `AVERAGE`, `MIN`, `MAX`, `COUNT` and `COUNTA`. Unknown functions yield
## `#NAME?`.

import std/[math, options, strutils]
import xlsx/formula/parser
import ./values

export values

type
  XlsxCalcContext* = object
    ## Supplies external values to `evaluate`.
    resolveCell*: proc(sheet: string, row, col: int): XlsxValue {.closure.}
      ## Resolve a single cell reference. `sheet` is empty for the current
      ## sheet. May be `nil`, in which case references evaluate to `#REF!`.
    resolveName*: proc(name: string): XlsxValue {.closure.}
      ## Resolve a defined name. May be `nil`, in which case names evaluate to
      ## `#REF!`.
    resolveRange*: proc(reference: XlsxFormulaReference): XlsxValue {.closure.}
      ## Resolve a range reference to an array value. May be `nil`, in which
      ## case ranges evaluate to `#REF!`.
    currentSheet*: string
      ## Sheet name used when a reference has no qualifier.

  XlsxEvalError* = object of CatchableError
    ## Raised for an internal evaluation failure on a malformed tree.

proc defaultContext*(): XlsxCalcContext =
  ## A context in which every reference and name is unresolved (`#REF!`).
  XlsxCalcContext()

# ----------------------------------------------------------------------------
# Array helpers
# ----------------------------------------------------------------------------

proc flattenSingle(v: XlsxValue): XlsxValue =
  ## Collapse a 1x1 array to its element; leave larger arrays untouched.
  if v.kind == xvkArray:
    if v.rows.len == 1 and v.rows[0].len == 1:
      return v.rows[0][0]
    return v
  v

iterator flatValues(v: XlsxValue): XlsxValue =
  ## Yield every scalar in `v`, flattening arrays.
  if v.kind == xvkArray:
    for row in v.rows:
      for item in row:
        yield item
  else:
    yield v

proc collectNumbers(v: XlsxValue, includeText: bool): seq[float] =
  ## Numbers from `v`, applying Excel's rule that text inside ranges is ignored
  ## by `SUM`/`AVERAGE`/`MIN`/`MAX`. `includeText` covers direct scalar args.
  for item in flatValues(v):
    case item.kind
    of xvkNumber: result.add item.number
    of xvkBoolean:
      if v.kind != xvkArray or includeText:
        result.add(if item.boolean: 1.0 else: 0.0)
    of xvkEmpty: discard
    of xvkString:
      if includeText and v.kind != xvkArray:
        let n = item.toNumber
        if n.isSome: result.add n.get
    else: discard

# ----------------------------------------------------------------------------
# Coercion of arguments
# ----------------------------------------------------------------------------

proc asNumber(v: XlsxValue): XlsxValue =
  if v.isError: return v
  let n = v.toNumber
  if n.isNone: return xlError(xcekValue)
  xlNumber(n.get)

proc asInt(v: XlsxValue): Option[int] =
  let n = asNumber(v)
  if n.isError: return none(int)
  some(int(round(n.number)))

proc asText(v: XlsxValue): XlsxValue =
  if v.isError: return v
  xlText(v.toText)

proc asBool(v: XlsxValue): XlsxValue =
  if v.isError: return v
  let b = v.toBool
  if b.isNone: return xlError(xcekValue)
  xlBool(b.get)

# ----------------------------------------------------------------------------
# Function library
# ----------------------------------------------------------------------------

proc fnSum(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  var total = 0.0
  for arg in args:
    if arg.isError: return arg
    for n in collectNumbers(arg, includeText = true):
      total += n
  xlNumber(total)

proc fnAverage(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  var
    total = 0.0
    count = 0
  for arg in args:
    if arg.isError: return arg
    for n in collectNumbers(arg, includeText = true):
      total += n
      inc count
  if count == 0: return xlError(xcekDiv0)
  xlNumber(total / count.float)

proc fnMin(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  var
    found = false
    best = 0.0
  for arg in args:
    if arg.isError: return arg
    for n in collectNumbers(arg, includeText = true):
      if not found or n < best:
        best = n
        found = true
  if not found: return xlNumber(0)
  xlNumber(best)

proc fnMax(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  var
    found = false
    best = 0.0
  for arg in args:
    if arg.isError: return arg
    for n in collectNumbers(arg, includeText = true):
      if not found or n > best:
        best = n
        found = true
  if not found: return xlNumber(0)
  xlNumber(best)

proc fnCount(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  var count = 0
  for arg in args:
    if arg.isError: return arg
    for item in flatValues(arg):
      if item.kind == xvkNumber: inc count
      elif item.kind == xvkString and arg.kind != xvkArray and
           item.toNumber.isSome:
        inc count
  xlNumber(count.float)

proc fnCountA(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  var count = 0
  for arg in args:
    if arg.isError: return arg
    for item in flatValues(arg):
      if item.kind != xvkEmpty: inc count
  xlNumber(count.float)

proc fnAbs(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 1: return xlError(xcekValue)
  let n = asNumber(args[0])
  if n.isError: return n
  xlNumber(abs(n.number))

proc fnSqrt(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 1: return xlError(xcekValue)
  let n = asNumber(args[0])
  if n.isError: return n
  if n.number < 0: return xlError(xcekNum)
  xlNumber(sqrt(n.number))

proc fnRound(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 2: return xlError(xcekValue)
  let
    n = asNumber(args[0])
    digits = asInt(args[1])
  if n.isError: return n
  if digits.isNone: return xlError(xcekValue)
  let factor = pow(10.0, digits.get.float)
  xlNumber(round(n.number * factor) / factor)

proc fnInt(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 1: return xlError(xcekValue)
  let n = asNumber(args[0])
  if n.isError: return n
  xlNumber(floor(n.number))

proc fnMod(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 2: return xlError(xcekValue)
  let
    a = asNumber(args[0])
    b = asNumber(args[1])
  if a.isError: return a
  if b.isError: return b
  if b.number == 0: return xlError(xcekDiv0)
  # Excel MOD is `a - b*INT(a/b)` and keeps the divisor's sign.
  xlNumber(a.number - b.number * floor(a.number / b.number))

proc fnSign(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 1: return xlError(xcekValue)
  let n = asNumber(args[0])
  if n.isError: return n
  xlNumber(if n.number > 0: 1.0 elif n.number < 0: -1.0 else: 0.0)

proc fnIf(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 2: return xlError(xcekValue)
  let cond = args[0].asBool
  if cond.isError: return cond
  if cond.boolean:
    args[1]
  elif args.len >= 3:
    args[2]
  else:
    xlBool(false)

proc fnAnd(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  var seen = false
  for arg in args:
    if arg.isError: return arg
    for item in flatValues(arg):
      if item.kind == xvkEmpty: continue
      let b = item.toBool
      if b.isNone: return xlError(xcekValue)
      if not b.get: return xlBool(false)
      seen = true
  if not seen: return xlError(xcekValue)
  xlBool(true)

proc fnOr(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  var seen = false
  for arg in args:
    if arg.isError: return arg
    for item in flatValues(arg):
      if item.kind == xvkEmpty: continue
      let b = item.toBool
      if b.isNone: return xlError(xcekValue)
      if b.get: return xlBool(true)
      seen = true
  if not seen: return xlError(xcekValue)
  xlBool(false)

proc fnNot(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 1: return xlError(xcekValue)
  let b = args[0].asBool
  if b.isError: return b
  xlBool(not b.boolean)

proc fnConcat(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  var text = ""
  for arg in args:
    if arg.isError: return arg
    for item in flatValues(arg):
      text.add item.toText
  xlText(text)

proc fnLen(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 1: return xlError(xcekValue)
  let t = args[0].asText
  if t.isError: return t
  xlNumber(t.text.len.float)

proc fnUpper(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 1: return xlError(xcekValue)
  let t = args[0].asText
  if t.isError: return t
  xlText(t.text.toUpperAscii)

proc fnLower(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 1: return xlError(xcekValue)
  let t = args[0].asText
  if t.isError: return t
  xlText(t.text.toLowerAscii)

proc fnTrim(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 1: return xlError(xcekValue)
  let t = args[0].asText
  if t.isError: return t
  var collapsed = ""
  var prevSpace = false
  for c in t.text:
    if c == ' ':
      if not prevSpace and collapsed.len > 0: collapsed.add c
      prevSpace = true
    else:
      collapsed.add c
      prevSpace = false
  while collapsed.len > 0 and collapsed[^1] == ' ':
    collapsed.setLen(collapsed.len - 1)
  xlText(collapsed)

proc fnNa(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  xlError(xcekNA)

proc fnIsError(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 1: return xlError(xcekValue)
  xlBool(args[0].isError)

proc fnIsNumber(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 1: return xlError(xcekValue)
  xlBool(args[0].kind == xvkNumber)

proc fnIsText(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 1: return xlError(xcekValue)
  xlBool(args[0].kind == xvkString)

proc fnIsBlank(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 1: return xlError(xcekValue)
  xlBool(args[0].kind == xvkEmpty)

proc fnIfError(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue =
  if args.len < 2: return xlError(xcekValue)
  if args[0].isError: args[1] else: args[0]

type
  EvalFn = proc(args: seq[XlsxValue], ctx: XlsxCalcContext): XlsxValue {.nimcall.}

proc functionTable(): seq[(string, EvalFn)] =
  ## The supported function names, uppercased.
  @[
    ("SUM", fnSum), ("AVERAGE", fnAverage), ("MIN", fnMin), ("MAX", fnMax),
    ("COUNT", fnCount), ("COUNTA", fnCountA), ("ABS", fnAbs), ("SQRT", fnSqrt),
    ("ROUND", fnRound), ("INT", fnInt), ("MOD", fnMod), ("SIGN", fnSign),
    ("IF", fnIf), ("AND", fnAnd), ("OR", fnOr), ("NOT", fnNot),
    ("CONCAT", fnConcat), ("CONCATENATE", fnConcat), ("LEN", fnLen),
    ("UPPER", fnUpper), ("LOWER", fnLower), ("TRIM", fnTrim), ("NA", fnNa),
    ("ISERROR", fnIsError), ("ISNUMBER", fnIsNumber), ("ISTEXT", fnIsText),
    ("ISBLANK", fnIsBlank), ("IFERROR", fnIfError)
  ]

proc lookupFunction(name: string): EvalFn =
  let upper = name.toUpperAscii
  for (fnName, fn) in functionTable():
    if fnName == upper: return fn
  nil

# ----------------------------------------------------------------------------
# Tree evaluation
# ----------------------------------------------------------------------------

proc evaluateNode(node: XlsxFormulaNode, ctx: XlsxCalcContext): XlsxValue

proc evalReference(node: XlsxFormulaNode, ctx: XlsxCalcContext): XlsxValue =
  let r = node.reference
  case r.kind
  of xfrCell, xfrR1C1:
    if ctx.resolveCell != nil:
      let sheet = if r.sheet.len > 0: r.sheet else: ctx.currentSheet
      return ctx.resolveCell(sheet, r.firstRow, r.firstCol)
    xlError(xcekRef)
  of xfrCellRange, xfrColRange, xfrRowRange, xfrStructured:
    if ctx.resolveRange != nil:
      ctx.resolveRange(r)
    else:
      xlError(xcekRef)

proc evaluateArgs(args: seq[XlsxFormulaNode], ctx: XlsxCalcContext): seq[XlsxValue] =
  for arg in args:
    result.add evaluateNode(arg, ctx)

proc evaluateNode(node: XlsxFormulaNode, ctx: XlsxCalcContext): XlsxValue =
  case node.kind
  of xfnNumber: xlNumber(node.number)
  of xfnString: xlText(node.text)
  of xfnBool: xlBool(node.boolean)
  of xfnError:
    let kind = errorKindFromText(node.text)
    if kind.isSome: xlError(kind.get) else: xlError(xcekValue)
  of xfnReference: evalReference(node, ctx)
  of xfnName:
    if ctx.resolveName != nil: ctx.resolveName(node.text)
    else: xlError(xcekName)
  of xfnParenthesized:
    evaluateNode(node.operand, ctx).flattenSingle
  of xfnUnary:
    case node.operator
    of "-": negate(evaluateNode(node.operand, ctx).flattenSingle)
    of "+": evaluateNode(node.operand, ctx).flattenSingle
    of "@": evaluateNode(node.operand, ctx).flattenSingle
    else: xlError(xcekValue)
  of xfnPostfix:
    if node.operator == "%": percent(evaluateNode(node.operand, ctx).flattenSingle)
    else: xlError(xcekValue)
  of xfnBinary:
    let
      left = evaluateNode(node.left, ctx).flattenSingle
      right = evaluateNode(node.right, ctx).flattenSingle
    if left.isError: return left
    if right.isError: return right
    case node.operator
    of "+": left + right
    of "-": left - right
    of "*": left * right
    of "/": left / right
    of "^": left ^ right
    of "&": concat(left, right)
    of "=": xlBool(left.equals(right))
    of "<>": xlBool(not left.equals(right))
    of "<": xlBool(left.compare(right) < 0)
    of ">": xlBool(left.compare(right) > 0)
    of "<=": xlBool(left.compare(right) <= 0)
    of ">=": xlBool(left.compare(right) >= 0)
    else: xlError(xcekValue)
  of xfnArray:
    var rows: seq[seq[XlsxValue]]
    for row in node.rows:
      var items: seq[XlsxValue]
      for item in row:
        items.add evaluateNode(item, ctx).flattenSingle
      rows.add items
    xlArray(rows)
  of xfnFunction:
    let fn = lookupFunction(node.text)
    if fn == nil:
      return xlError(xcekName)
    fn(evaluateArgs(node.args, ctx), ctx)

proc evaluate*(node: XlsxFormulaNode, ctx = defaultContext()): XlsxValue =
  ## Evaluate a parsed formula tree.
  ##
  ## References and names are resolved through `ctx`; arithmetic and the built-in
  ## function library run directly. Returns `xlEmpty()` for `nil`.
  if node == nil: return xlEmpty()
  evaluateNode(node, ctx).flattenSingle

proc evaluateFormula*(formula: string, ctx = defaultContext()): XlsxValue =
  ## Tokenize, parse and evaluate `formula` in one call.
  ##
  ## Syntax errors are reported as `#VALUE!`; evaluation errors as the matching
  ## Excel error value.
  try:
    let tree = parseFormula(formula)
    evaluate(tree, ctx)
  except XlsxFormulaError:
    xlError(xcekValue)
