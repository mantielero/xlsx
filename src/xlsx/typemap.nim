#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

## Typed mapping between Nim values and worksheets.
##
## `toSheet` converts a sequence of objects or tuples into an `XlSheetData`
## value; `writeSheet` streams that value through the constant-memory writer.
## `fromSheet` consumes a worksheet from the streaming reader and rebuilds the
## sequence. Header names default to field names and can be overridden with
## `{.xlColumn: "Name".}` inside an `xlType:` block.
##
## Only direct object or tuple fields are mapped; nested records are intentionally
## left to the caller. `Option[T]` is represented by an explicit empty cell, and
## `DateTime`/`Time` values use a date-formatted Excel serial number.

import std/[macros, math, options, strutils, times]
import ./core/styles
import ./reader/stream as readstream
import ./util/autofit
import ./writer/styles
import ./writer/stream as writestream

runnableExamples:
  import std/[options, os, times]
  import xlsx/reader/stream
  import xlsx/writer/stream
  xlType:
    type Person = object
      name {.xlColumn: "Full Name".}: string
      born: DateTime
      nickname: Option[string]

  let people = @[Person(
    name: "Ada",
    born: dateTime(1985, mDec, 10, 12, 30, zone = utc()),
    nickname: none(string))]
  let data = toSheet(people)
  doAssert data.header == @["Full Name", "born", "nickname"]

  let path = getTempDir() / "xl-typemap-example.xlsx"
  var book = openStreamingWriter(path)
  book.writeSheet(data)
  book.close()

  let reader = openReader(path)
  let loaded = fromSheet[Person](reader.sheet(0))
  reader.close()
  doAssert loaded[0].name == "Ada"
  doAssert loaded[0].nickname.isNone
  removeFile(path)

const
  DateTimeFormat* = "yyyy-mm-dd hh:mm:ss"
    ## Number format used for `DateTime` and `Time` fields.

type
  XlTypeMapError* = object of CatchableError
    ## Raised for unsupported fields, missing columns and invalid cell values.

  XlSheetCell* = object
    ## A write cell plus the style it needs before being handed to the writer.
    value*: XlWriteCell
      ## Typed value produced by `toSheet`.
    format*: Option[Style] = none(Style)
      ## Style to register with `XlFormatRegistry` when the sheet is written.

  XlSheetData* = object
    ## In-memory sheet produced by `toSheet`.
    header*: seq[string] = @[]
      ## Column labels. Empty when headers are disabled.
    rows*: seq[seq[XlSheetCell]] = @[]
      ## Data rows in declaration order.

proc xlColumnName*(T: typedesc, field: string): string =
  ## Return the header label for `field`; generated `xlType` overloads override it.
  field

proc failMap(message: string) {.noreturn.} =
  raise newException(XlTypeMapError, message)

proc dateStyle(): Style =
  Style(numFmt: NumFmt(code: DateTimeFormat))

proc excelSerial(value: DateTime): float =
  let
    utcValue = utc(value)
    minimum = dateTime(1900, mJan, 1, zone = utc())
  if utcValue < minimum:
    failMap("dates before 1900-01-01 cannot be stored in Excel")
  let duration = utcValue - dateTime(1899, mDec, 31, zone = utc())
  result = (duration.inSeconds.float + utcValue.nanosecond.float / 1_000_000_000.0) /
    86400.0
  # Excel deliberately treats 1900 as a leap year; later serials shift one day.
  if utcValue >= dateTime(1900, mMar, 1, zone = utc()):
    result += 1.0
  if result > 2958465.0:
    failMap("date is outside the Excel serial range: " & $utcValue)

proc serialToDate(serial: float): DateTime =
  if classify(serial) in {fcNan, fcInf, fcNegInf} or serial < 0.0 or
     serial > 2958465.0:
    failMap("date serial outside Excel range: " & $serial)
  var adjusted = serial
  if adjusted >= 60.0:
    adjusted -= 1.0
  let
    whole = floor(adjusted)
    seconds = round((adjusted - whole) * 86400.0).int
    base = dateTime(1899, mDec, 31, zone = utc())
  result = base + whole.int.days + seconds.seconds

proc parseDateText(value: string): DateTime =
  if value.len == 0:
    failMap("empty date value")
  if value.len >= 10 and value[4] == '-' and value[7] == '-':
    try:
      if value.len == 10:
        return parse(value, "yyyy-MM-dd", utc())
      return parse(value, "yyyy-MM-dd'T'HH:mm:ss", utc())
    except CatchableError:
      discard
  try:
    result = serialToDate(parseFloat(value))
  except CatchableError as exc:
    failMap("invalid date value: " & value & " (" & exc.msg & ")")

proc xlToCell*(value: string): XlSheetCell =
  ## Map a string field to a text cell.
  XlSheetCell(value: textCell(value))

proc xlToCell*(value: char): XlSheetCell =
  ## Map a character field to a text cell.
  XlSheetCell(value: textCell($value))

proc xlToCell*(value: bool): XlSheetCell =
  ## Map a boolean field to a boolean cell.
  XlSheetCell(value: boolCell(value))

proc xlToCell*[T: SomeNumber](value: T): XlSheetCell =
  ## Map an integer or float field to a numeric cell.
  XlSheetCell(value: numberCell(value))

proc xlToCell*[T: enum](value: T): XlSheetCell =
  ## Map an enum field to its identifier text.
  XlSheetCell(value: textCell($value))

proc xlToCell*(value: DateTime): XlSheetCell =
  ## Map a `DateTime` to a UTC Excel serial with a date number format.
  XlSheetCell(value: numberCell(excelSerial(value)), format: some(dateStyle()))

proc xlToCell*(value: Time): XlSheetCell =
  ## Map a `Time` instant to a UTC Excel serial with a date number format.
  xlToCell(utc(value))

proc xlToCell*(value: XlWriteCell): XlSheetCell =
  ## Use an already typed write cell unchanged.
  XlSheetCell(value: value)

proc xlToCell*(value: XlSheetCell): XlSheetCell =
  ## Use an already mapped sheet cell unchanged.
  value

proc xlToCell*[T](value: Option[T]): XlSheetCell =
  ## Map `none` to an empty cell and `some` to the contained value.
  if value.isNone: XlSheetCell(value: emptyCell()) else: xlToCell(value.get)

proc cellAt(row: XlStreamRow, column: int): XlStreamCell {.used.} =
  ## Return a cell for `column`, synthesising an empty cell past the row end.
  if column >= 0 and column < row.cells.len:
    row.cells[column]
  else:
    XlStreamCell(col: column, kind: sctEmpty)

proc findColumn(header: seq[string], name: string): int =
  ## Find a header label, ignoring case; return -1 when absent.
  for index, value in header:
    if cmpIgnoreCase(value, name) == 0:
      return index
  -1

proc xlFromCell*(cell: XlStreamCell, dest: string): string =
  ## Read a text value; empty cells become empty strings.
  discard dest
  if cell.kind == sctEmpty: "" else: cell.value

proc xlFromCell*(cell: XlStreamCell, dest: char): char =
  ## Read a single character; empty cells become the null character.
  discard dest
  if cell.kind == sctEmpty: '\0' else:
    if cell.value.len == 0: failMap("empty character in cell " & cell.reference)
    cell.value[0]

proc xlFromCell*(cell: XlStreamCell, dest: bool): bool =
  ## Read a boolean cell.
  discard dest
  if cell.kind == sctEmpty:
    false
  else:
    case cell.value.toLowerAscii
    of "1", "true", "yes":
      true
    of "0", "false", "no":
      false
    else:
      failMap("invalid boolean in cell " & cell.reference & ": " & cell.value)

proc xlFromCell*[T: SomeNumber](cell: XlStreamCell, dest: T): T =
  ## Read a numeric cell into any integer or float field.
  discard dest
  if cell.kind == sctEmpty:
    return default(T)
  try:
    when T is SomeSignedInt:
      result = T(parseBiggestInt(cell.value))
    elif T is SomeUnsignedInt:
      result = T(parseBiggestUInt(cell.value))
    else:
      result = T(parseFloat(cell.value))
  except CatchableError as exc:
    failMap("invalid number in cell " & cell.reference & ": " & cell.value &
            " (" & exc.msg & ")")

proc xlFromCell*[T: enum](cell: XlStreamCell, dest: T): T =
  ## Read an enum field from its identifier text.
  discard dest
  if cell.kind == sctEmpty:
    return default(T)
  try:
    result = parseEnum[T](cell.value)
  except CatchableError as exc:
    failMap("invalid " & $T & " in cell " & cell.reference & ": " & cell.value &
            " (" & exc.msg & ")")

proc xlFromCell*(cell: XlStreamCell, dest: DateTime): DateTime =
  ## Read a date cell; styled serials, `t="d"` values and serial text are accepted.
  discard dest
  if cell.kind == sctEmpty:
    default(DateTime)
  elif cell.kind == sctDate:
    cell.dateTimeValue
  else:
    parseDateText(cell.value)

proc xlFromCell*(cell: XlStreamCell, dest: Time): Time =
  ## Read a date cell as a UTC instant.
  discard dest
  xlFromCell(cell, default(DateTime)).toTime()

proc xlFromCell*[T](cell: XlStreamCell, dest: Option[T]): Option[T] =
  ## Read an empty cell as `none` and any other value as `some`.
  discard dest
  if cell.kind == sctEmpty: none(T) else: some(xlFromCell(cell, default(T)))

proc writeSheet*(writer: XlStreamingWriter, data: XlSheetData, firstRow = 1,
                 fit = defaultAutofitOptions()) =
  ## Stream `data` into `writer`, registering pending styles before each row.
  ##
  ## The optional header is written at `firstRow`; data rows follow immediately.
  ## When `fit.enabled` is true, column widths and row heights are computed from
  ## the embedded font metrics and emitted with the worksheet.
  var
    rowNumber = firstRow
    heights: seq[float] = @[]
    prepared: seq[seq[XlWriteCell]] = @[]
  if fit.enabled:
    prepared = newSeq[seq[XlWriteCell]](data.rows.len)
    for r, row in data.rows:
      prepared[r] = newSeq[XlWriteCell](row.len)
      for c, item in row:
        prepared[r][c] = item.value
        if item.format.isSome:
          prepared[r][c].style = writer.registry.registerFormat(item.format.get)
    writer.setColumnWidths(autoFitColumnWidths(data.header, prepared, fit))
    heights = autoFitRowHeights(prepared, fit)
  if data.header.len > 0:
    var header = newSeq[XlWriteCell](data.header.len)
    for index, label in data.header:
      header[index] = textCell(label)
    let headerHeight =
      if fit.enabled: autoFitRowHeights(@[header], fit)[0] else: 0.0
    writer.writeRow(rowNumber, header, headerHeight)
    inc rowNumber
  for r, row in data.rows:
    if fit.enabled:
      writer.writeRow(rowNumber, prepared[r], heights[r])
    else:
      var cells = newSeq[XlWriteCell](row.len)
      for index, item in row:
        var value = item.value
        if item.format.isSome:
          value.style = writer.registry.registerFormat(item.format.get)
        cells[index] = value
      writer.writeRow(rowNumber, cells)
    inc rowNumber

proc unwrapField(node: NimNode): NimNode =
  ## Return the field identifier behind export markers and field pragmas.
  result = node
  while true:
    if result.kind == nnkPragmaExpr:
      result = result[0]
    elif result.kind == nnkPostfix:
      result = result[1]
    else:
      break

proc collectFields(impl: NimNode): seq[NimNode] =
  ## Collect direct `IdentDefs` fields from an object or tuple implementation.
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
    error("toSheet/fromSheet require an object or tuple type", root)

macro xlType*(body: untyped): untyped =
  ## Rewrite `{.xlColumn: "Name".}` field pragmas before semantic analysis.
  ##
  ## Nim rejects arguments on user pragmas, so the macro removes each such
  ## pragma before semantic analysis and emits an `xlColumnName` overload
  ## returning the requested label.
  proc transformField(field: NimNode, typeName: NimNode,
                      overloads: var NimNode): NimNode =
    var transformed = field.copyNimTree()
    if transformed[0].kind != nnkPragmaExpr:
      return transformed
    var override: NimNode = nil
    var replacement = nnkPragma.newTree()
    for pragma in transformed[0][1]:
      if pragma.kind == nnkExprColonExpr and pragma[0].eqIdent("xlColumn"):
        override = pragma[1]
      else:
        replacement.add pragma
    if override == nil:
      return transformed
    let fieldLit = newLit($unwrapField(transformed[0]))
    if replacement.len == 0:
      transformed[0] = transformed[0][0]
    else:
      transformed[0][1] = replacement
    overloads.add quote do:
      proc xlColumnName*(T: typedesc[`typeName`], field: string): string =
        result = field
        if field == `fieldLit`:
          result = `override`
    transformed

  result = newStmtList()
  for statement in body:
    if statement.kind != nnkTypeSection:
      result.add statement
      continue
    var section = statement.copyNimTree()
    var overloads = nnkStmtList.newTree()
    for index in 0 ..< section.len:
      var typedef = section[index]
      if typedef.kind != nnkTypeDef:
        continue
      var implementation = typedef[2]
      case implementation.kind
      of nnkObjectTy:
        for childIndex in 0 ..< implementation.len:
          var child = implementation[childIndex]
          if child.kind == nnkRecList:
            for fieldIndex in 0 ..< child.len:
              child[fieldIndex] = transformField(
                child[fieldIndex], typedef[0], overloads)
          implementation[childIndex] = child
      of nnkTupleTy:
        for fieldIndex in 0 ..< implementation.len:
          implementation[fieldIndex] = transformField(
            implementation[fieldIndex], typedef[0], overloads)
      else:
        continue
      typedef[2] = implementation
      section[index] = typedef
    result.add section
    result.add overloads

macro toSheetImpl*(items: typed, includeHeader: bool): untyped =
  ## Build an `XlSheetData` value from a sequence of objects or tuples.
  let T = items.getTypeInst[1]
  let fields = collectFields(T.getImpl)
  if fields.len == 0:
    error("toSheet requires at least one mapped field", T)
  let
    isTuple = (if T.getImpl.kind == nnkTypeDef:
                 T.getImpl[2].kind == nnkTupleTy else: T.getImpl.kind == nnkTupleTy)
    dataVar = genSym(nskVar, "xlSheet")
    itemVar = genSym(nskForVar, "xlItem")
    rowVar = genSym(nskVar, "xlRow")
    fieldCount = newLit(fields.len)
  var headerItems: seq[NimNode] = @[]
  var rowItems = nnkStmtList.newTree()
  for index, field in fields:
    let
      labelName = $unwrapField(field[0])
      labelLit = newLit(labelName)
      fieldIdent = ident(labelName)
      sampleType = newCall(ident"typeof",
                           nnkBracketExpr.newTree(items, newLit(0)))
    headerItems.add newCall(ident"xlColumnName", sampleType, labelLit)
    let access =
      if isTuple:
        nnkBracketExpr.newTree(itemVar, newLit(index))
      else:
        nnkDotExpr.newTree(itemVar, fieldIdent)
    rowItems.add newAssignment(
      nnkBracketExpr.newTree(rowVar, newLit(index)),
      newCall(ident"xlToCell", access))
  let headerExpr = nnkPrefix.newTree(ident"@", nnkBracket.newTree(headerItems))
  result = quote do:
    var `dataVar` = XlSheetData()
    if `includeHeader`:
      `dataVar`.header = `headerExpr`
    for `itemVar` in `items`:
      var `rowVar` = newSeq[XlSheetCell](`fieldCount`)
      `rowItems`
      `dataVar`.rows.add `rowVar`
    `dataVar`

template toSheet*[T](items: seq[T], includeHeader = true): untyped =
  ## Convert `items` to an `XlSheetData` value with one header row by default.
  toSheetImpl(items, includeHeader)

macro fromSheetImpl*(sample: typed, sheet: XlStreamSheet,
                     hasHeader: bool): untyped =
  ## Rebuild a `seq[T]` from a streamed worksheet.
  let T = sample.getTypeInst[1]
  let fields = collectFields(T.getImpl)
  if fields.len == 0:
    error("fromSheet requires at least one mapped field", T)
  let
    isTuple = (if T.getImpl.kind == nnkTypeDef:
                 T.getImpl[2].kind == nnkTupleTy else: T.getImpl.kind == nnkTupleTy)
    resultVar = genSym(nskVar, "xlItems")
    rowVar = genSym(nskForVar, "xlRow")
    headerVar = genSym(nskVar, "xlHeader")
    columnsVar = genSym(nskVar, "xlColumns")
    firstVar = genSym(nskVar, "xlFirst")
    valueVar = genSym(nskVar, "xlValue")
    currentRowVar = genSym(nskLet, "xlCurrentRow")
  var setup = nnkStmtList.newTree()
  var columnValues = nnkBracket.newTree()
  for index in 0 ..< fields.len:
    columnValues.add newLit(index)
  let
    columnIndices = nnkPrefix.newTree(ident"@", columnValues)
    sampleType = newCall(ident"typeof",
                           nnkBracketExpr.newTree(sample, newLit(0)))
  for index, field in fields:
    let
      labelLit = newLit($unwrapField(field[0]))
      indexLit = newLit(index)
      columnNameVar = genSym(nskLet, "xlColumnName")
      columnSlot = nnkBracketExpr.newTree(columnsVar, indexLit)
    setup.add nnkLetSection.newTree(nnkIdentDefs.newTree(
      columnNameVar, newEmptyNode(),
      newCall(ident"xlColumnName", sampleType.copyNimTree(), labelLit)))
    setup.add newAssignment(columnSlot.copyNimTree(),
                            newCall(bindSym"findColumn", headerVar, columnNameVar))
    setup.add newIfStmt((
      nnkInfix.newTree(ident"<", columnSlot, newLit(0)),
      quote do:
        failMap("missing column '" & `columnNameVar` & "' in worksheet header")))
  var assignments = nnkStmtList.newTree()
  for index, field in fields:
    let
      indexLit = newLit(index)
      access =
        if isTuple:
          nnkBracketExpr.newTree(valueVar, indexLit)
        else:
          nnkDotExpr.newTree(valueVar, ident($unwrapField(field[0])))
    assignments.add newAssignment(
      access,
      newCall(ident"xlFromCell",
              newCall(bindSym"cellAt", currentRowVar,
                      nnkBracketExpr.newTree(columnsVar, indexLit)),
              access))
  result = quote do:
    var `resultVar`: seq[`T`] = @[]
    var `headerVar`: seq[string] = @[]
    var `columnsVar` = `columnIndices`
    var `firstVar` = true
    for `rowVar` in `sheet`.rows:
      if `firstVar`:
        `firstVar` = false
        if `hasHeader`:
          for cell in `rowVar`.cells:
            `headerVar`.add cell.value
          `setup`
          continue
      let `currentRowVar` = `rowVar`
      var `valueVar`: `T` = default(typeof(`sample`[0]))
      `assignments`
      `resultVar`.add `valueVar`
    `resultVar`

template fromSheet*[T](sheet: XlStreamSheet, hasHeader = true): untyped =
  ## Read a worksheet into a `seq[T]`, using its first row as headers by default.
  fromSheetImpl(newSeq[T](), sheet, hasHeader)
