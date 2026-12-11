#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Function-name qualification for formulas written to `.xlsx` files.
##
## Excel stores formulas in a canonical form regardless of the UI language. A
## function introduced after the original ECMA-376 specification (an Excel 2010+
## "future" function) must be stored with an `_xlfn.` prefix, dynamic-array
## functions with `_xlfn._xlws.`, and `LAMBDA` parameters with `_xlpm.`.
## Without the prefix Excel shows `#NAME?`.
##
## `qualifyFormula` scans a formula and prefixes the known function names. It is
## idempotent: a name that already carries a prefix is left untouched.

import std/[sets, strutils]

type
  XlsxFunctionNamespace* = enum
    ## Prefix family used when storing a function.
    xfnNone
      ## No prefix needed.
    xfnFuture
      ## `_xlfn.` — Excel 2010+ future function.
    xfnXlws
      ## `_xlfn._xlws.` — dynamic-array worksheet function.
    xfnXlpm
      ## `_xlpm.` — `LAMBDA`/`LET` parameter.

const
  FutureFunctions* = [
    "ACOT", "ACOTH", "AGGREGATE", "ARABIC", "ARRAYTOTEXT", "BASE", "BETA.DIST",
    "BETA.INV", "BINOM.DIST.RANGE", "BINOM.DIST", "BINOM.INV", "BITAND",
    "BITLSHIFT", "BITOR", "BITRSHIFT", "BITXOR", "CEILING.MATH",
    "CEILING.PRECISE", "CHISQ.DIST.RT", "CHISQ.DIST", "CHISQ.INV.RT",
    "CHISQ.INV", "CHISQ.TEST", "COMBINA", "CONCAT", "CONFIDENCE.NORM",
    "CONFIDENCE.T", "COTH", "COT", "COVARIANCE.P", "COVARIANCE.S", "CSCH",
    "CSC", "DAYS", "DECIMAL", "ERF.PRECISE", "ERFC.PRECISE", "EXPON.DIST",
    "F.DIST.RT", "F.DIST", "F.INV.RT", "F.INV", "F.TEST", "FILTERXML",
    "FLOOR.MATH", "FLOOR.PRECISE", "FORECAST.ETS.CONFINT",
    "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "FORECAST.ETS",
    "FORECAST.LINEAR", "FORMULATEXT", "GAMMA.DIST", "GAMMA.INV",
    "GAMMALN.PRECISE", "GAMMA", "GAUSS", "HYPGEOM.DIST", "IFNA", "IFS", "IMAGE",
    "IMCOSH", "IMCOT", "IMCSCH", "IMCSC", "IMSECH", "IMSEC", "IMSINH", "IMTAN",
    "ISFORMULA", "ISOMITTED", "ISOWEEKNUM", "LET", "LOGNORM.DIST", "LOGNORM.INV",
    "MAXIFS", "MINIFS", "MODE.MULT", "MODE.SNGL", "MUNIT", "NEGBINOM.DIST",
    "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV", "NUMBERVALUE",
    "PDURATION", "PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTRANK.EXC",
    "PERCENTRANK.INC", "PERMUTATIONA", "PHI", "POISSON.DIST", "QUARTILE.EXC",
    "QUARTILE.INC", "QUERYSTRING", "RANK.AVG", "RANK.EQ", "RRI", "SECH", "SEC",
    "SHEETS", "SHEET", "SKEW.P", "STDEV.P", "STDEV.S", "T.DIST.2T", "T.DIST.RT",
    "T.DIST", "T.INV.2T", "T.INV", "T.TEST", "TEXTAFTER", "TEXTBEFORE",
    "TEXTJOIN", "UNICHAR", "UNICODE", "VALUETOTEXT", "VAR.P", "VAR.S",
    "WEBSERVICE", "WEIBULL.DIST", "XMATCH", "XOR", "Z.TEST"
  ]
    ## Excel 2010+ functions stored with an `_xlfn.` prefix.

  DynamicArrayFunctions* = [
    "ANCHORARRAY", "BYCOL", "BYROW", "CHOOSECOLS", "CHOOSEROWS", "DROP",
    "EXPAND", "HSTACK", "LAMBDA", "MAKEARRAY", "MAP", "RANDARRAY", "REDUCE",
    "SCAN", "SINGLE", "SEQUENCE", "SORTBY", "SWITCH", "TAKE", "TEXTSPLIT",
    "TOCOL", "TOROW", "UNIQUE", "VSTACK", "WRAPCOLS", "WRAPROWS", "XLOOKUP"
  ]
    ## Dynamic-array functions stored with an `_xlfn.` prefix.

  XlwsFunctions* = [
    "FILTER", "SORT"
  ]
    ## Dynamic-array functions stored with `_xlfn._xlws.`.

runnableExamples:
  doAssert functionNamespace("XLOOKUP") == xfnFuture
  doAssert functionNamespace("FILTER") == xfnXlws
  doAssert functionNamespace("FILTERXML") == xfnFuture
  doAssert functionNamespace("SUM") == xfnNone
  doAssert qualifyFormula("=XLOOKUP(A1,B1,C1)") ==
    "=_xlfn.XLOOKUP(A1,B1,C1)"
  doAssert qualifyFormula("=_xlfn.XLOOKUP(A1,B1,C1)") ==
    "=_xlfn.XLOOKUP(A1,B1,C1)"
  doAssert qualifyFormula("=FILTER(A1:A3,B1:B3>0)") ==
    "=_xlfn._xlws.FILTER(A1:A3,B1:B3>0)"

proc containsName(table: openArray[string], name: string): bool =
  for item in table:
    if item == name:
      return true

proc functionNamespace*(name: string): XlsxFunctionNamespace =
  ## Prefix family a function name belongs to, or `xfnNone`.
  let upper = name.toUpperAscii
  if containsName(XlwsFunctions, upper): xfnXlws
  elif containsName(DynamicArrayFunctions, upper): xfnFuture
  elif containsName(FutureFunctions, upper): xfnFuture
  else: xfnNone

proc prefixFor*(kind: XlsxFunctionNamespace): string =
  ## Literal prefix written before a function name.
  case kind
  of xfnNone: ""
  of xfnFuture: "_xlfn."
  of xfnXlws: "_xlfn._xlws."
  of xfnXlpm: "_xlpm."

proc isNameStart(c: char): bool {.inline.} =
  (c >= 'A' and c <= 'Z') or (c >= 'a' and c <= 'z') or c == '_'

proc isNameChar(c: char): bool {.inline.} =
  isNameStart(c) or (c >= '0' and c <= '9') or c == '.'

proc qualifyFormula*(formula: string): string =
  ## Prefix recognised future, dynamic-array and `LAMBDA` parameter names.
  ##
  ## The scan preserves string literals, quoted sheet names, structured
  ## references and already-prefixed names. A bare name is only a candidate
  ## when it is followed by `(` (a function call).
  var i = 0
  while i < formula.len:
    let c = formula[i]
    if c == '"' or c == '\'':
      let quote = c
      result.add c
      inc i
      while i < formula.len:
        result.add formula[i]
        if formula[i] == quote:
          inc i
          if i < formula.len and formula[i] == quote:
            result.add formula[i]
            inc i
            continue
          break
        inc i
      continue
    if c == '[':
      var depth = 0
      while i < formula.len:
        let bracket = formula[i]
        result.add bracket
        inc i
        if bracket == '[':
          inc depth
        elif bracket == ']':
          dec depth
          if depth == 0: break
      continue
    if isNameStart(c) and (i == 0 or
        (not isNameChar(formula[i - 1]) and formula[i - 1] != '.')):
      let start = i
      var j = i
      while j < formula.len and isNameChar(formula[j]):
        inc j
      let ident = formula[start ..< j]
      let nextIsParen = j < formula.len and formula[j] == '('
      if nextIsParen:
        if ident == "_xlpm":
          # Already expanded LAMBDA parameter usage; copy verbatim.
          result.add formula[start ..< j]
          i = j
          continue
        let kind = functionNamespace(ident)
        if kind != xfnNone:
          result.add prefixFor(kind)
        result.add ident
        i = j
        continue
      result.add formula[start ..< j]
      i = j
      continue
    result.add c
    inc i

proc qualifyLambdaParameters*(formula: string,
                              parameters: openArray[string]): string =
  ## Return `formula` with each `parameters` entry prefixed by `_xlpm.` where it
  ## appears as a bare identifier. Used when authoring `LAMBDA`/`LET` formulas.
  var names = initHashSet[string]()
  for parameter in parameters:
    names.incl parameter
  var i = 0
  while i < formula.len:
    let c = formula[i]
    if c == '"' or c == '\'':
      let quote = c
      result.add c
      inc i
      while i < formula.len:
        result.add formula[i]
        if formula[i] == quote:
          inc i
          if i < formula.len and formula[i] == quote:
            result.add formula[i]
            inc i
            continue
          break
        inc i
      continue
    if isNameStart(c) and (i == 0 or
        (not isNameChar(formula[i - 1]) and formula[i - 1] != '.')):
      let start = i
      var j = i
      while j < formula.len and isNameChar(formula[j]):
        inc j
      let ident = formula[start ..< j]
      if ident in names:
        result.add "_xlpm."
      result.add ident
      i = j
      continue
    result.add c
    inc i
