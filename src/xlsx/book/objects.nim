#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Object <-> row mapping for the v2 facade.
##
## `writeObjects` writes a `seq[T]` starting at an A1 cell, optionally with a
## header row. `readObjects` rebuilds a `seq[T]` from the cells below a header
## row. Field order is declaration order; tuple types are supported too.
##
## Conversions use `Value` (`string`, numbers, `bool`, `DateTime`, and enums as
## text). Fields can be `Option[T]` to represent empty cells.
##
## The mapping macros expand in the caller's scope, so the helpers they emit are
## exported and resolved with `bindSym`.

import std/[macros, options, strutils, times]
import ../core/value
import ./bookapi

proc cellToValue*(cell: Cell): Value {.inline.} =
  ## The cell's `Value` (helper for the object macros).
  cell.value

proc parseA1Local*(value: string): tuple[row, col: int] =
  ## 1-based A1 parse (helper for the object macros).
  var i = 0
  var col = 0
  while i < value.len and value[i] in {'A'..'Z', 'a'..'z', '$'}:
    if value[i] != '$':
      col = col * 26 + (ord(value[i].toUpperAscii) - ord('A') + 1)
    inc i
  var row = 0
  while i < value.len and value[i] in {'0'..'9', '$'}:
    if value[i] != '$':
      row = row * 10 + (ord(value[i]) - ord('0'))
    inc i
  (row, col)

# ----------------------------------------------------------------------------
# Value <-> field conversions
# ----------------------------------------------------------------------------

proc valueToField*[T](v: Value, field: var T) =
  ## Assign `v` to a typed field (`Option[T]`, string, bool, DateTime, enum or
  ## number).
  when T is Option[string]:
    if v.isEmpty: field = none(string) else: field = some(v.asString)
  elif T is Option[bool]:
    if v.isEmpty: field = none(bool) else: field = some(v.asBool)
  elif T is Option[DateTime]:
    if v.isEmpty: field = none(DateTime) else: field = v.asDateTime
  elif T is Option[int]:
    if v.isEmpty: field = none(int) else: field = some(v.asInt)
  elif T is Option[int64]:
    if v.isEmpty: field = none(int64) else: field = some(int64(v.asFloat))
  elif T is Option[float]:
    if v.isEmpty: field = none(float) else: field = some(v.asFloat)
  elif T is Option:
    if v.isEmpty: field = none(typeof(field.get)) else:
      field = some(typeof(field.get)(v.asFloat))
  elif T is string:
    field = v.asString
  elif T is bool:
    field = v.asBool
  elif T is DateTime:
    field = v.asDateTime.get(DateTime())
  elif T is enum:
    let s = v.asString
    if s.len > 0:
      field = parseEnum[T](s)
  else:
    field = T(v.asFloat)

proc fieldToValue*[T](field: T): Value =
  ## Convert a typed field to a `Value`.
  when T is Option:
    if field.isSome: fieldToValue(field.get) else: emptyValue()
  elif T is string:
    textValue(field)
  elif T is bool:
    boolValue(field)
  elif T is DateTime:
    dateValue(field)
  elif T is enum:
    textValue($field)
  else:
    numberValue(field.float)

# ----------------------------------------------------------------------------
# Field collection
# ----------------------------------------------------------------------------

proc fieldName(field: NimNode): string =
  ## Name of a field from an `IdentDefs` node, behind `*` export markers.
  var node = field
  if node.kind == nnkIdentDefs:
    node = node[0]
  if node.kind == nnkPostfix:
    node = node[1]
  $node

proc collectObjectFields(impl: NimNode): seq[NimNode] =
  var root = if impl.kind == nnkTypeDef: impl[2] else: impl
  case root.kind
  of nnkObjectTy:
    for child in root:
      if child.kind == nnkRecList:
        for field in child:
          if field.kind == nnkIdentDefs:
            result.add field
  of nnkTupleTy:
    for field in root:
      if field.kind == nnkIdentDefs:
        result.add field
  else:
    error("writeObjects/readObjects require an object or tuple type", root)

macro writeObjectsImpl*(sheet: Sheet, start: string, items: typed,
                        header: bool): untyped =
  ## `writeObjects` body: write header then each item row.
  let T = items.getTypeInst[1]
  let fields = collectObjectFields(T.getImpl)
  if fields.len == 0:
    error("writeObjects requires at least one field", T)
  let
    startRow = genSym(nskLet, "xlRow")
    startCol = genSym(nskLet, "xlCol")
    rowOffset = genSym(nskVar, "xlR")
    itemVar = genSym(nskForVar, "xlItem")
    posVar = genSym(nskLet, "xlPos")
    fv = bindSym"fieldToValue"
    parseA1 = bindSym"parseA1Local"
    tv = bindSym"textValue"
  var headerExpr = nnkBracket.newTree()
  for field in fields:
    headerExpr.add newLit(fieldName(field))
  var writeRow = nnkStmtList.newTree()
  for i, field in fields:
    let fieldIdent = ident(fieldName(field))
    let idx = newLit(i)
    writeRow.add quote do:
      `sheet`[`startRow` + `rowOffset`, `startCol` + `idx`] =
        `fv`(`itemVar`.`fieldIdent`)
  result = quote do:
    let `posVar` = `parseA1`(`start`)
    let `startRow` = `posVar`.row
    let `startCol` = `posVar`.col
    var `rowOffset` = 0
    if `header`:
      let headers = @`headerExpr`
      for i, h in headers:
        `sheet`[`startRow`, `startCol` + i] = `tv`(h)
      inc `rowOffset`
    for `itemVar` in `items`:
      `writeRow`
      inc `rowOffset`

macro readObjectsImpl*(sheet: Sheet, start: string, TypeParam: typedesc,
                       header: bool): untyped =
  ## `readObjects` body: map columns below the start cell back to objects.
  let fields = collectObjectFields(TypeParam.getImpl)
  if fields.len == 0:
    error("readObjects requires at least one field", TypeParam)
  let
    startRow = genSym(nskLet, "xlRow0")
    startCol = genSym(nskLet, "xlCol0")
    posVar = genSym(nskLet, "xlPos0")
    probeVar = genSym(nskVar, "xlProbe")
    lastRowVar = genSym(nskVar, "xlLast")
    rowVar = genSym(nskVar, "xlR")
    resultVar = genSym(nskVar, "xlItems")
    sampleVar = genSym(nskVar, "xlSample")
    fieldCount = newLit(fields.len)
    v2f = bindSym"valueToField"
    c2v = bindSym"cellToValue"
    parseA1 = bindSym"parseA1Local"
  var assign = nnkStmtList.newTree()
  for i, field in fields:
    let fieldIdent = ident(fieldName(field))
    let idx = newLit(i)
    assign.add quote do:
      `v2f`(`c2v`(`sheet`[`rowVar`, `startCol` + `idx`]),
            `sampleVar`.`fieldIdent`)
  result = quote do:
    var `resultVar`: seq[`TypeParam`] = @[]
    let `posVar` = `parseA1`(`start`)
    let `startRow` = `posVar`.row
    let `startCol` = `posVar`.col
    var `lastRowVar` = `startRow`
    var `probeVar` = `startRow` + (if `header`: 1 else: 0)
    while true:
      var anyCell = false
      for i in 0 ..< `fieldCount`:
        if not `sheet`[`probeVar`, `startCol` + i].value.isEmpty:
          anyCell = true
      if not anyCell:
        break
      `lastRowVar` = `probeVar`
      inc `probeVar`
    var `rowVar` = `startRow` + (if `header`: 1 else: 0)
    while `rowVar` <= `lastRowVar`:
      var `sampleVar`: `TypeParam`
      `assign`
      `resultVar`.add `sampleVar`
      inc `rowVar`
    `resultVar`

template writeObjects*[T](sheet: Sheet, start: string, items: seq[T],
                          header = true) =
  ## Write `items` starting at `start` (A1), one object per row.
  writeObjectsImpl(sheet, start, items, header)

macro readObjects*(sheet: Sheet, start: string, T: typedesc,
                   header = true): untyped =
  ## Read a `seq[T]` starting below `start` (A1). Call as
  ## `sheet.readObjects[T]("A1")`.
  result = getAst(readObjectsImpl(sheet, start, T, header))
