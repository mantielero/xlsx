#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## A1 reference rewriting for structural edits.
##
## Inserting or deleting rows and columns changes the coordinates of existing
## cells. This module rewrites the A1 references that appear in formula text and
## in plain reference strings (validation ranges, conditional-formatting ranges,
## table references, hyperlinks, drawing anchors). It works on text and builds
## no workbook model.
##
## Structural edits shift *both* relative and absolute references, matching
## Excel: the `$` markers are preserved in the output but do not prevent a
## reference from moving. References qualified with another sheet name are left
## untouched unless that sheet is named explicitly. String literals, structured
## references (`[...]`) and function names (`LOG10(`) are never rewritten.

import std/[options, strutils]

type
  XlsxRefAxis* = enum
    ## Axis affected by a structural edit.
    xraRow
      ## Rows are inserted or deleted.
    xraCol
      ## Columns are inserted or deleted.

  XlsxRefOperation* = enum
    ## Kind of structural edit.
    xroInsert
    xroDelete

  XlsxRefEdit* = object
    ## A structural edit described by a single axis, position and count.
    ##
    ## `at` is a zero-based index: inserting rows at `at` moves every row with
    ## index `>= at` down by `count`; deleting removes the rows
    ## `at ..< at + count`.
    axis*: XlsxRefAxis
    operation*: XlsxRefOperation
    at*: int
    count*: int

  XlsxRefEditError* = object of CatchableError
    ## Raised when an `XlsxRefEdit` has a negative position or a non-positive
    ## count.

const
  MaxRows = 1_048_576
  MaxCols = 16_384

type
  RefKind = enum
    rkCell
    rkCellRange
    rkColRange
    rkRowRange

  RefEndpoint = object
    col: int
    row: int
    absCol: bool
    absRow: bool

  ParsedA1Ref = object
    kind: RefKind
    first: RefEndpoint
    last: RefEndpoint

runnableExamples:
  let insert = XlsxRefEdit(axis: xraRow, operation: xroInsert, at: 3, count: 2)
  doAssert rewriteFormula("A1+A4:A5", insert) == "A1+A6:A7"
  let delete = XlsxRefEdit(axis: xraRow, operation: xroDelete, at: 3, count: 2)
  doAssert rewriteFormula("A3+A6", delete) == "A3+A4"
  doAssert rewriteFormula("A4", delete) == "#REF!"

proc isAsciiLetter(c: char): bool {.inline.} =
  (c >= 'A' and c <= 'Z') or (c >= 'a' and c <= 'z')

proc isAsciiDigit(c: char): bool {.inline.} =
  c >= '0' and c <= '9'

proc isNameChar(c: char): bool {.inline.} =
  isAsciiLetter(c) or isAsciiDigit(c) or c == '_' or c == '.'

proc upperAscii(c: char): char {.inline.} =
  if c >= 'a' and c <= 'z': char(ord(c) - ord('a') + ord('A')) else: c

proc lettersOf(col: int): string =
  var value = col + 1
  while value > 0:
    dec value
    result.insert($char(ord('A') + value mod 26), 0)
    value = value div 26

proc formatCol(ep: RefEndpoint): string {.inline.} =
  (if ep.absCol: "$" else: "") & lettersOf(ep.col)

proc formatRow(ep: RefEndpoint): string {.inline.} =
  (if ep.absRow: "$" else: "") & $(ep.row + 1)

proc formatCell(ep: RefEndpoint): string {.inline.} =
  formatCol(ep) & formatRow(ep)

proc formatParsed(p: ParsedA1Ref): string =
  case p.kind
  of rkCell:
    formatCell(p.first)
  of rkCellRange:
    formatCell(p.first) & ":" & formatCell(p.last)
  of rkColRange:
    formatCol(p.first) & ":" & formatCol(p.last)
  of rkRowRange:
    formatRow(p.first) & ":" & formatRow(p.last)

proc parseEndpoint(s: string, start: int):
    tuple[ok: bool, next: int, ep: RefEndpoint] =
  var i = start
  var firstDollar = false
  if i < s.len and s[i] == '$':
    firstDollar = true
    inc i
  let colStart = i
  var col = 0
  while i < s.len and isAsciiLetter(s[i]):
    col = col * 26 + (ord(upperAscii(s[i])) - ord('A') + 1)
    inc i
  if i > colStart:
    let absCol = firstDollar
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
        return (false, start, RefEndpoint())
      return (true, i, RefEndpoint(col: col - 1, row: row - 1,
                                   absCol: absCol, absRow: absRow))
    if absRow or col < 1 or col > MaxCols:
      return (false, start, RefEndpoint())
    return (true, i, RefEndpoint(col: col - 1, row: -1,
                                 absCol: absCol, absRow: false))
  else:
    let absRow = firstDollar
    let rowStart = i
    var row = 0
    while i < s.len and isAsciiDigit(s[i]):
      row = row * 10 + (ord(s[i]) - ord('0'))
      inc i
    if i == rowStart or row < 1 or row > MaxRows:
      return (false, start, RefEndpoint())
    return (true, i, RefEndpoint(col: -1, row: row - 1,
                                 absCol: false, absRow: absRow))

proc boundaryOk(s: string, idx: int): bool =
  if idx >= s.len: return true
  let c = s[idx]
  if isNameChar(c): return false
  if c in {'(', '[', '{', '!'}: return false
  true

proc parseReferenceAt(s: string, start: int):
    tuple[ok: bool, next: int, parsed: ParsedA1Ref] =
  let first = parseEndpoint(s, start)
  if not first.ok:
    return (false, start, ParsedA1Ref())
  if first.next < s.len and s[first.next] == ':':
    let second = parseEndpoint(s, first.next + 1)
    if not second.ok:
      return (false, start, ParsedA1Ref())
    let
      a = first.ep
      b = second.ep
    var kind: RefKind
    if a.row >= 0 and a.col >= 0 and b.row >= 0 and b.col >= 0:
      kind = rkCellRange
    elif a.row < 0 and b.row < 0 and a.col >= 0 and b.col >= 0:
      kind = rkColRange
    elif a.col < 0 and b.col < 0 and a.row >= 0 and b.row >= 0:
      kind = rkRowRange
    else:
      return (false, start, ParsedA1Ref())
    if not boundaryOk(s, second.next):
      return (false, start, ParsedA1Ref())
    return (true, second.next, ParsedA1Ref(kind: kind, first: a, last: b))
  if first.ep.row < 0 or first.ep.col < 0:
    return (false, start, ParsedA1Ref())
  if not boundaryOk(s, first.next):
    return (false, start, ParsedA1Ref())
  return (true, first.next,
          ParsedA1Ref(kind: rkCell, first: first.ep, last: first.ep))

proc applyIndex(value: int, edit: XlsxRefEdit): int =
  case edit.operation
  of xroInsert:
    if value >= edit.at: value + edit.count else: value
  of xroDelete:
    if value < edit.at: value
    elif value >= edit.at + edit.count: value - edit.count
    else: -1

proc applySpan(first, last: int, edit: XlsxRefEdit):
    tuple[ok: bool, first: int, last: int] =
  case edit.operation
  of xroInsert:
    if first >= edit.at: (true, first + edit.count, last + edit.count)
    elif last >= edit.at: (true, first, last + edit.count)
    else: (true, first, last)
  of xroDelete:
    let stop = edit.at + edit.count
    if last < edit.at: (true, first, last)
    elif first >= stop: (true, first - edit.count, last - edit.count)
    elif first >= edit.at and last < stop: (false, 0, 0)
    else:
      let
        newFirst = if first >= edit.at: edit.at else: first
        newLast = if last >= stop: last - edit.count else: edit.at - 1
      if newLast < newFirst: (false, 0, 0)
      else: (true, newFirst, newLast)

proc clampRow(value: int): int {.inline.} =
  if value > MaxRows - 1: MaxRows - 1 else: value

proc clampCol(value: int): int {.inline.} =
  if value > MaxCols - 1: MaxCols - 1 else: value

proc shiftParsed(p: ParsedA1Ref, edit: XlsxRefEdit): string =
  case p.kind
  of rkCell:
    var
      row = p.first.row
      col = p.first.col
      deleted = false
    if edit.axis == xraRow:
      row = applyIndex(row, edit)
      if row < 0: deleted = true
    else:
      col = applyIndex(col, edit)
      if col < 0: deleted = true
    if deleted: return "#REF!"
    var ep = p.first
    ep.row = clampRow(row)
    ep.col = clampCol(col)
    formatCell(ep)
  of rkCellRange:
    var
      first = p.first
      last = p.last
    if edit.axis == xraRow:
      let span = applySpan(first.row, last.row, edit)
      if not span.ok: return "#REF!"
      first.row = clampRow(span.first)
      last.row = clampRow(span.last)
    else:
      let span = applySpan(first.col, last.col, edit)
      if not span.ok: return "#REF!"
      first.col = clampCol(span.first)
      last.col = clampCol(span.last)
    if first.row > last.row or first.col > last.col:
      return "#REF!"
    formatCell(first) & ":" & formatCell(last)
  of rkColRange:
    if edit.axis != xraCol: return formatParsed(p)
    let span = applySpan(p.first.col, p.last.col, edit)
    if not span.ok: return "#REF!"
    var
      first = p.first
      last = p.last
    first.col = clampCol(span.first)
    last.col = clampCol(span.last)
    if first.col > last.col: return "#REF!"
    formatCol(first) & ":" & formatCol(last)
  of rkRowRange:
    if edit.axis != xraRow: return formatParsed(p)
    let span = applySpan(p.first.row, p.last.row, edit)
    if not span.ok: return "#REF!"
    var
      first = p.first
      last = p.last
    first.row = clampRow(span.first)
    last.row = clampRow(span.last)
    if first.row > last.row: return "#REF!"
    formatRow(first) & ":" & formatRow(last)

proc normalizeSheet(name: string): string =
  ## Case-insensitive sheet name comparison; an external `[n]` prefix is kept
  ## separately by the caller.
  result = name.strip.toLowerAscii

proc qualifierBefore(s: string, bangPos: int):
    tuple[text: string, isError: bool, isExternal: bool] =
  var j = bangPos - 1
  if j < 0:
    return ("", false, false)
  if s[j] == '\'':
    var k = j - 1
    while k >= 0:
      if s[k] == '\'':
        if k > 0 and s[k - 1] == '\'':
          k -= 2
          continue
        break
      dec k
    if k >= 0:
      let raw = s[k + 1 ..< j]
      var text = ""
      var m = 0
      while m < raw.len:
        text.add raw[m]
        if raw[m] == '\'' and m + 1 < raw.len and raw[m + 1] == '\'':
          inc m
        inc m
      return (text, false, false)
    return ("", false, false)
  var start = bangPos
  while start > 0 and (isNameChar(s[start - 1]) or s[start - 1] in {'[', ']'}):
    dec start
  let text = s[start ..< bangPos]
  if start > 0 and s[start - 1] == '#':
    return ("", true, false)
  let external = text.len > 0 and text[0] == '['
  (text, false, external)

proc rewriteText(source: string, edit: XlsxRefEdit,
                 sheetFilter: Option[string]): string =
  var
    i = 0
    hasQualifier = false
    isExternal = false
    qualifier = ""
  while i < source.len:
    let c = source[i]
    if c == '"' or c == '\'':
      let quote = c
      result.add c
      inc i
      while i < source.len:
        result.add source[i]
        if source[i] == quote:
          inc i
          if i < source.len and source[i] == quote:
            result.add source[i]
            inc i
            continue
          break
        inc i
      continue
    if c == '[':
      var depth = 0
      while i < source.len:
        let bracket = source[i]
        result.add bracket
        inc i
        if bracket == '[':
          inc depth
        elif bracket == ']':
          dec depth
          if depth == 0: break
      continue
    if c == '!':
      let found = qualifierBefore(source, i)
      hasQualifier = not found.isError
      isExternal = found.isExternal
      qualifier = found.text
      result.add c
      inc i
      continue

    let tokenStart = isAsciiLetter(c) or c == '$' or isAsciiDigit(c)
    if tokenStart and (i == 0 or not isNameChar(source[i - 1])):
      let parsed = parseReferenceAt(source, i)
      if parsed.ok:
        let shift =
          if isExternal: false
          elif not hasQualifier: true
          elif sheetFilter.isNone: true
          else:
            let sheet = sheetFilter.get
            sheet.len > 0 and
              normalizeSheet(qualifier) == normalizeSheet(sheet)
        if shift:
          result.add shiftParsed(parsed.parsed, edit)
        else:
          result.add source[i ..< parsed.next]
        i = parsed.next
        hasQualifier = false
        isExternal = false
        qualifier = ""
        continue

    if c != ' ' and c != '\t':
      hasQualifier = false
      isExternal = false
      qualifier = ""
    result.add c
    inc i

proc validateEdit(edit: XlsxRefEdit) =
  if edit.at < 0:
    raise newException(XlsxRefEditError,
      "reference edit position must be non-negative")
  if edit.count < 1:
    raise newException(XlsxRefEditError, "reference edit count must be positive")

proc rewriteFormula*(formula: string, edit: XlsxRefEdit, sheet = ""): string =
  ## Rewrite A1 references in `formula` after a structural edit.
  ##
  ## Unqualified references are always rewritten. References qualified with a
  ## sheet name are rewritten only when `sheet` names that sheet, so a formula
  ## that points at another worksheet keeps pointing there.
  validateEdit(edit)
  rewriteText(formula, edit, some(sheet))

proc rewriteReference*(reference: string, edit: XlsxRefEdit): string =
  ## Rewrite A1 references in a plain reference string.
  ##
  ## Unlike `rewriteFormula`, every reference is rewritten regardless of any
  ## sheet qualifier, because callers pass ranges known to belong to the edited
  ## sheet (validation ranges, table references, drawing anchors, ...). Whitespace
  ## between references is preserved, so space-separated lists work.
  validateEdit(edit)
  rewriteText(reference, edit, none(string))
