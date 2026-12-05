#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

## Ergonomic v2 API for creating, reading and editing workbooks.
##
## Indices are 1-based at this boundary (`ws[3, 2]` is `B3`) and A1 references
## are accepted everywhere. The types wrap the editor engine (`book/workbook`):
##
## - `Workbook` — `newWorkbook`, `openWorkbook`, `addSheet`, `[]`, `save`, `close`;
## - `Sheet`    — cell read/write by A1 or `(row, col)`, `append`, `range`;
## - `Cell`     — a handle to one cell (`value`, typed accessors);
## - `Range`    — a rectangle of cells.
##
## Reading returns `Value`; writing accepts `Value` or any primitive that
## converts to it (`string`, numbers, `bool`, `DateTime`).

import std/[os, strutils, tables, times]
import ../core/value
import ../core/refs
import ../core/errors
import ../core/style
import ../formula/future
import ./model
import ./convert
import ./sheetxml
import ./workbook
import ./create
import ./structure
import ../protection
import ./features
export features, create
import ./styletable

export value, refs

type
  Workbook* = ref object
    ## A workbook that can be created or opened for editing.
    doc: XlWorkbookDocument
    owned: bool
      ## True when this handle opened/created the document (so `save` may write).

  Sheet* = ref object
    ## One worksheet of a `Workbook`.
    book: Workbook
    index: int

  Cell* = object
    ## A handle to one cell (`sheet` + 1-based row/column).
    sheet*: Sheet
    row*: int
      ## 1-based row.
    col*: int
      ## 1-based column.

  Range* = object
    ## A rectangle of cells (1-based, inclusive).
    sheet*: Sheet
    firstRow*, firstCol*: int
    lastRow*, lastCol*: int

# ----------------------------------------------------------------------------
# Reference parsing
# ----------------------------------------------------------------------------

proc parseA1(value: string): tuple[row, col: int] =
  ## `C5` -> (5, 3) with 1-based coordinates.
  var i = 0
  var col = 0
  while i < value.len and value[i] in {'A'..'Z', 'a'..'z', '$'}:
    if value[i] != '$':
      col = col * 26 + (ord(value[i].toUpperAscii) - ord('A') + 1)
    inc i
  var row = 0
  while i < value.len and (value[i] in {'0'..'9', '$'}):
    if value[i] != '$':
      row = row * 10 + (ord(value[i]) - ord('0'))
    inc i
  (row, col)

proc a1Ref(row, col: int): string =
  ## (1-based row, 1-based col) -> A1, e.g. (3, 2) -> "B3".
  cellRef((row - 1, col - 1))

# ----------------------------------------------------------------------------
# Workbook
# ----------------------------------------------------------------------------

proc newWorkbook*(name = "Sheet1", kind = xckXlsx): Workbook =
  ## Create a new workbook with one worksheet called `name`.
  ##
  ## `kind` selects the package flavour (`.xlsx`, `.xlsm`, `.xltx`, `.xltm`),
  ## which only changes the workbook main-part content type. The workbook lives
  ## in a temporary file until it is saved; `save("out.xlsx")` writes it to the
  ## requested path.
  let seed = getTempDir() / "xl-new-" & $getCurrentProcessId() & "-" &
    $epochTime().int & ".xlsx"
  writeMinimalPackage(seed, name, kind)
  let doc = openWorkbookDocument(seed)
  doc.created = true
  doc.styleTable = newStyleTable(existingCount = 1)
  Workbook(doc: doc, owned: true)

proc addSheet*(wb: Workbook, name: string): Sheet =
  ## Add a new empty worksheet called `name` and return it.
  ##
  ## The sheet part, workbook relationship, content type and `<sheet>` entry
  ## are created immediately; the sheet is written on `save`.
  if wb.doc == nil:
    raise newException(XlError, "workbook is not open")
  discard wb.doc.addSheetDocument(name)
  Sheet(book: wb, index: wb.doc.sheets.len - 1)

proc openWorkbook*(path: string, password = ""): Workbook =
  ## Open an existing workbook for editing (lazy sheet loading).
  Workbook(doc: openWorkbookDocument(path, password), owned: true)

proc sheetCount*(wb: Workbook): int =
  ## Number of worksheets, or 0 for a not-yet-opened workbook.
  if wb.doc == nil: 0 else: wb.doc.sheets.len

proc `[]`*(wb: Workbook, index: int): Sheet =
  ## Worksheet by 1-based index.
  Sheet(book: wb, index: index - 1)

proc `[]`*(wb: Workbook, name: string): Sheet =
  ## Worksheet by name.
  for i, s in wb.doc.sheets:
    if s.name == name:
      return Sheet(book: wb, index: i)
  raise newException(XlError, "sheet not found: " & name)

proc active*(wb: Workbook): Sheet =
  ## The first worksheet.
  Sheet(book: wb, index: 0)

proc save*(wb: Workbook, path = "") =
  ## Save the workbook. With `path` empty it is saved back to its own path.
  saveWorkbookDocument(wb.doc, path)

proc close*(wb: Workbook) =
  ## Release the workbook's open files.
  if wb.doc != nil:
    close(wb.doc)
    wb.doc = nil

# ----------------------------------------------------------------------------
# Sheet internals
# ----------------------------------------------------------------------------

proc ensureSheet(sheet: Sheet): XlBookSheet =
  let doc = sheet.book.doc
  if doc == nil:
    raise newException(XlError, "workbook is not open")
  if sheet.index < 0 or sheet.index >= doc.sheets.len:
    raise newException(XlError, "sheet index out of range")
  result = doc.sheets[sheet.index]
  result.ensureLoaded(doc.pkg)

proc modelOf(sheet: Sheet): XlSheetModel {.inline.} =
  sheet.ensureSheet().document.model

proc name*(sheet: Sheet): string =
  ## Worksheet name.
  sheet.book.doc.sheets[sheet.index].name

proc continuesWith(text, prefix: string, at: int): bool =
  ## Whether `text` has `prefix` starting at byte `at`.
  if at + prefix.len > text.len: return false
  for k in 0 ..< prefix.len:
    if text[at + k] != prefix[k]: return false
  true

proc unescapeXmlText(text: string): string =
  ## Decode the XML entities the tokenizer would emit for element text.
  result = newStringOfCap(text.len)
  var i = 0
  while i < text.len:
    if text[i] == '&':
      if text.continuesWith("&amp;", i): result.add '&'; i += 5
      elif text.continuesWith("&lt;", i): result.add '<'; i += 4
      elif text.continuesWith("&gt;", i): result.add '>'; i += 4
      elif text.continuesWith("&quot;", i): result.add '"'; i += 6
      elif text.continuesWith("&apos;", i): result.add char(39); i += 6
      else: result.add text[i]; inc i
    else:
      result.add text[i]
      inc i

proc findSstTag(xml, local: string, startAt: int): int =
  ## Offset of `<[prefix:]local` (opening tag) at/after `startAt`, or -1.
  var i = startAt
  while true:
    let lt = xml.find('<', i)
    if lt < 0: return -1
    if lt + 1 >= xml.len:
      return -1
    var j = lt + 1
    while j < xml.len and (xml[j] in {'a'..'z', 'A'..'Z', '_', ':'}):
      inc j
    let name = xml[lt + 1 ..< j]
    let localName = if ':' in name: name[name.rfind(':') + 1 .. ^1] else: name
    if localName == local and j < xml.len and xml[j] in {'>', ' ', '/'}:
      return lt
    i = lt + 1

proc findSstClose(xml, local: string, startAt: int): int =
  ## Offset of `</[prefix:]local>` at/after `startAt`, or -1.
  var i = startAt
  while true:
    let p = xml.find("</", i)
    if p < 0: return -1
    let close = xml.find(">", p)
    if close < 0: return -1
    let name = xml[p + 2 ..< close]
    let localName = if ':' in name: name[name.rfind(':') + 1 .. ^1] else: name
    if localName == local: return p
    i = p + 2

proc sharedStrings(sheet: Sheet): seq[string] =
  ## Shared strings of the workbook, if present. Each `<si>` becomes one string;
  ## rich-text runs (`<r><t>`) are concatenated in document order.
  let doc = sheet.book.doc
  if doc == nil or not doc.pkg.hasPart("xl/sharedStrings.xml"):
    return @[]
  let xml = doc.pkg.readPart("xl/sharedStrings.xml")
  var i = 0
  while true:
    let open = findSstTag(xml, "si", i)
    if open < 0:
      break
    let gt = xml.find('>', open)
    if gt < 0:
      break
    if xml[gt - 1] == '/':
      result.add ""
      i = gt + 1
      continue
    let close = findSstClose(xml, "si", gt)
    if close < 0:
      break
    let body = xml[gt + 1 ..< close]
    var text = ""
    var j = 0
    while true:
      let t = findSstTag(body, "t", j)
      if t < 0:
        break
      let tgt = body.find('>', t)
      if tgt < 0:
        break
      if body[tgt - 1] == '/':
        j = tgt + 1
        continue
      let tclose = findSstClose(body, "t", tgt)
      if tclose < 0:
        break
      text.add unescapeXmlText(body[tgt + 1 ..< tclose])
      j = tclose + 4
    result.add text
    i = close + 5

# ----------------------------------------------------------------------------
# Cell read / write
# ----------------------------------------------------------------------------

proc cellModel(sheet: Sheet, row, col: int): XlCellValue {.inline.} =
  sheet.modelOf().cell(row - 1, col - 1)

proc value*(cell: Cell): Value =
  ## The cell's value. Numeric cells whose style is a date format are returned
  ## as `xvkDate` so callers can read them as dates.
  let model = cell.sheet.cellModel(cell.row, cell.col)
  result = toPublicValue(model, cell.sheet.sharedStrings)
  if result.kind == xvkNumber and model.style > 0:
    let doc = cell.sheet.book.doc
    if doc != nil and styleIsDate(doc, model.style):
      result.kind = xvkDate

proc `[]`*(sheet: Sheet, a1: string): Cell =
  ## Cell by A1 reference.
  let (row, col) = parseA1(a1)
  Cell(sheet: sheet, row: row, col: col)

proc `[]`*(sheet: Sheet, rc: (int, int)): Cell =
  ## Cell by 1-based `(row, col)`.
  Cell(sheet: sheet, row: rc[0], col: rc[1])

proc `[]`*(sheet: Sheet, row, col: int): Cell =
  ## Cell by 1-based row and column (`ws[3, 2]` is `B3`).
  Cell(sheet: sheet, row: row, col: col)

proc `[]=`*(cell: Cell, value: Value) =
  ## Write a value into the cell.
  let sheet = cell.sheet
  var modelValue = toModelValue(value)
  if value.kind == xvkDate and modelValue.style == 0:
    # Give date cells the built-in date number format (id 14, m/d/yy) so Excel
    # displays them as dates. Requires a created workbook's style table.
    let wb = sheet.book
    if wb.doc != nil and wb.doc.styleTable != nil:
      modelValue.style = wb.doc.styleTable.register(
        XlStyle(numFmt: XlNumFmt(code: some("m/d/yyyy"))))
  sheet.modelOf().setCell(cell.row - 1, cell.col - 1, modelValue)
  sheet.ensureSheet().dirty = true

proc `[]=`*(sheet: Sheet, a1: string, value: Value) =
  ## Write a value by A1 reference.
  sheet[a1][] = value

proc `[]=`*(sheet: Sheet, rc: (int, int), value: Value) =
  ## Write a value by 1-based `(row, col)`.
  sheet[rc][] = value

proc `[]=`*(sheet: Sheet, row, col: int, value: Value) =
  ## Write a value by 1-based row and column.
  sheet[(row, col)][] = value

# ----------------------------------------------------------------------------
# Range
# ----------------------------------------------------------------------------

proc range*(sheet: Sheet, a1: string): Range =
  ## A rectangle from an A1 range (`A1:C3`) or a single cell (`B2`).
  let colon = a1.find(':')
  if colon < 0:
    let (row, col) = parseA1(a1)
    Range(sheet: sheet, firstRow: row, firstCol: col, lastRow: row, lastCol: col)
  else:
    let (r1, c1) = parseA1(a1[0 ..< colon])
    let (r2, c2) = parseA1(a1[colon + 1 .. ^1])
    Range(sheet: sheet,
          firstRow: min(r1, r2), firstCol: min(c1, c2),
          lastRow: max(r1, r2), lastCol: max(c1, c2))

iterator cells*(r: Range): Cell =
  ## Iterate the cells of a range in row-major order.
  for row in r.firstRow .. r.lastRow:
    for col in r.firstCol .. r.lastCol:
      yield Cell(sheet: r.sheet, row: row, col: col)

iterator items*(r: Range): Cell =
  ## Iterate the cells of a range in row-major order (`for c in range`).
  for row in r.firstRow .. r.lastRow:
    for col in r.firstCol .. r.lastCol:
      yield Cell(sheet: r.sheet, row: row, col: col)

proc `[]=`*(r: Range, value: Value) =
  ## Write the same value into every cell of the range.
  for row in r.firstRow .. r.lastRow:
    for col in r.firstCol .. r.lastCol:
      Cell(sheet: r.sheet, row: row, col: col)[] = value

proc refText*(cell: Cell): string =
  ## A1 reference of a cell.
  a1Ref(cell.row, cell.col)

proc refText*(r: Range): string =
  ## A1 reference of a range.
  a1Ref(r.firstRow, r.firstCol) & ":" & a1Ref(r.lastRow, r.lastCol)

# ----------------------------------------------------------------------------
# append / merge / freeze / column width
# ----------------------------------------------------------------------------

proc append*(sheet: Sheet, values: varargs[Value]) =
  ## Append a row after the last used row.
  ##
  ## With no prior cells the first `append` writes row 1.
  let model = sheet.modelOf()
  var nextRow = 0
  for row in model.rows:
    nextRow = row + 1
  for i, value in values:
    Cell(sheet: sheet, row: nextRow + 1, col: i + 1)[] = value

proc merge*(r: Range) =
  ## Merge the cells of a range into one.
  let bs = r.sheet.ensureSheet()
  let a1 = a1Ref(r.firstRow, r.firstCol) & ":" & a1Ref(r.lastRow, r.lastCol)
  if a1 notin bs.document.merges:
    bs.document.merges.add a1
  bs.dirty = true

proc freeze*(sheet: Sheet, rows = 0, cols = 0) =
  ## Freeze `rows` top rows and `cols` left columns.
  let bs = sheet.ensureSheet()
  bs.document.freezeRows = rows
  bs.document.freezeCols = cols
  bs.dirty = true

type
  Column* = object
    ## A column handle for setting width.
    sheet*: Sheet
    index*: int
      ## Zero-based column index.

proc col*(sheet: Sheet, index: int): Column =
  ## Column by 1-based index.
  Column(sheet: sheet, index: index - 1)

proc col*(sheet: Sheet, name: string): Column =
  ## Column by A1 letters (`"A"`, `"C"`).
  var idx = 0
  for c in name:
    let upper = c.toUpperAscii
    if upper < 'A' or upper > 'Z':
      raise newException(XlError, "invalid column name: " & name)
    idx = idx * 26 + (ord(upper) - ord('A') + 1)
  Column(sheet: sheet, index: idx - 1)

proc `width=`*(c: Column, width: float) =
  ## Set the width of a column (character units).
  let bs = c.sheet.ensureSheet()
  for item in bs.document.columnWidths.mitems:
    if item.col == c.index:
      item.width = width
      bs.dirty = true
      return
  bs.document.columnWidths.add XlColumnWidth(col: c.index, width: width)
  bs.dirty = true

proc range*(wb: Workbook, a1: string): Range =
  ## Range on the active (first) worksheet.
  wb.active.range(a1)

proc col*(wb: Workbook, name: string): Column =
  ## Column on the active (first) worksheet.
  wb.active.col(name)

proc freeze*(wb: Workbook, rows = 0, cols = 0) =
  ## Freeze panes on the active (first) worksheet.
  wb.active.freeze(rows, cols)

# ----------------------------------------------------------------------------
# Styles
# ----------------------------------------------------------------------------

type
  Style* = object
    ## An immutable cell style, combinable with `+`.
    raw*: XlStyle

proc style*(bold = false, italic = false, size = 0.0,
            fill = "", color = "", numFmt = ""): Style =
  ## Build a style from keyword-ish options.
  ##
  ## `fill`/`color` accept `#RRGGBB`/`AARRGGBB` hex; `numFmt` is a number-format
  ## code (for example `"0.00"` or `"yyyy-mm-dd"`).
  var font = XlFont()
  if bold: font.bold = some(true)
  if italic: font.italic = some(true)
  if size > 0: font.size = some(size)
  if color.len > 0: font.color = some(XlColor(rgb: some(color)))
  result.raw = XlStyle(font: font)
  if fill.len > 0:
    result.raw.fill = XlFill(patternFill: some(XlPattern(
      patternType: some("solid"), fgColor: some(XlColor(rgb: some(fill))))))
  if numFmt.len > 0:
    result.raw.numFmt = XlNumFmt(code: some(numFmt))

proc `+`*(a, b: Style): Style =
  ## Combine two styles, `b` overriding `a` field by field.
  result = a
  template over(dst: untyped, src: untyped) =
    if src.isSome: dst = src
  over(result.raw.font.name, b.raw.font.name)
  over(result.raw.font.size, b.raw.font.size)
  over(result.raw.font.bold, b.raw.font.bold)
  over(result.raw.font.italic, b.raw.font.italic)
  over(result.raw.font.strike, b.raw.font.strike)
  over(result.raw.font.underline, b.raw.font.underline)
  over(result.raw.font.color, b.raw.font.color)
  over(result.raw.fill.patternFill, b.raw.fill.patternFill)
  over(result.raw.fill.gradientFill, b.raw.fill.gradientFill)
  over(result.raw.border.left, b.raw.border.left)
  over(result.raw.border.right, b.raw.border.right)
  over(result.raw.border.top, b.raw.border.top)
  over(result.raw.border.bottom, b.raw.border.bottom)
  over(result.raw.alignment.horizontal, b.raw.alignment.horizontal)
  over(result.raw.alignment.vertical, b.raw.alignment.vertical)
  over(result.raw.alignment.wrapText, b.raw.alignment.wrapText)
  over(result.raw.numFmt.code, b.raw.numFmt.code)

proc `style=`*(cell: Cell, s: Style) =
  ## Apply a style to a cell.
  ##
  ## Works on created and opened workbooks: new records are appended to the
  ## file's `styles.xml` and the cell gets the new `s=` index; existing records
  ## are preserved.
  let wb = cell.sheet.book
  if wb.doc == nil or wb.doc.styleTable == nil:
    raise newException(XlError, "workbook is not open")
  let id = wb.doc.styleTable.register(s.raw)
  let sheet = cell.sheet.ensureSheet()
  var v = sheet.document.model.cell(cell.row - 1, cell.col - 1)
  v.style = id
  sheet.document.model.setCell(cell.row - 1, cell.col - 1, v)
  sheet.dirty = true

proc `style=`*(r: Range, s: Style) =
  ## Apply a style to every cell of a range.
  for cell in r:
    cell.style = s

proc rawFontBold*(s: Style): bool =
  ## Whether the style's font is bold.
  s.raw.font.bold.get(false)

proc rawFontSize*(s: Style): float =
  ## The style's font size, or 0 when unset.
  s.raw.font.size.get(0.0)

proc rawNumFmt*(s: Style): string =
  ## The style's number-format code, or "" when unset.
  s.raw.numFmt.code.get("")

proc rawFill*(s: Style): string =
  ## The style's solid fill RGB (without `#`), or "" when unset.
  if s.raw.fill.patternFill.isSome:
    let p = s.raw.fill.patternFill.get
    if p.fgColor.isSome: p.fgColor.get.rgb.get("")
    else: ""
  else: ""

# ----------------------------------------------------------------------------
# Formulas
# ----------------------------------------------------------------------------

proc stripEquals(f: string): string {.inline.} =
  ## Excel stores formulas without a leading `=`.
  if f.len > 0 and f[0] == '=': f[1 .. ^1] else: f

proc formula*(cell: Cell): string =
  ## The cell's formula text (without `=`), or "" when it has none.
  cell.sheet.modelOf().cell(cell.row - 1, cell.col - 1).formula

proc `formula=`*(cell: Cell, f: string) =
  ## Set the cell's formula, qualifying Excel 2010+ function names.
  let sheet = cell.sheet
  let model = sheet.modelOf()
  var v = model.cell(cell.row - 1, cell.col - 1)
  v.formula = qualifyFormula(stripEquals(f))
  if v.kind == xckEmpty:
    v = XlCellValue(kind: xckNumber, number: 0, stringIndex: -1,
                    style: v.style, formula: v.formula)
  model.setCell(cell.row - 1, cell.col - 1, v)
  sheet.ensureSheet().dirty = true

proc `formula=`*(r: Range, f: string) =
  ## Set the same formula in every cell of a range.
  for cell in r:
    cell.formula = f

proc `arrayFormula=`*(cell: Cell, f: string) =
  ## Set a legacy CSE array formula on the top-left cell of its range. Use
  ## `arrayRef=` afterwards to give the range, or `arrayFormula(cell, f, ref)`.
  let sheet = cell.sheet
  let model = sheet.modelOf()
  var v = model.cell(cell.row - 1, cell.col - 1)
  v.formula = qualifyFormula(stripEquals(f))
  v.formulaArray = true
  if v.kind == xckEmpty:
    v = XlCellValue(kind: xckNumber, number: 0, stringIndex: -1,
                    style: v.style, formula: v.formula, formulaArray: true)
  model.setCell(cell.row - 1, cell.col - 1, v)
  sheet.ensureSheet().dirty = true

proc arrayFormula*(cell: Cell, f, range: string) =
  ## Set a legacy CSE array formula with its `ref` range.
  cell.arrayFormula = f
  let sheet = cell.sheet
  var v = sheet.modelOf().cell(cell.row - 1, cell.col - 1)
  v.formulaRef = range
  sheet.modelOf().setCell(cell.row - 1, cell.col - 1, v)
  sheet.ensureSheet().dirty = true

proc dynamicFormula*(cell: Cell, f, range: string) =
  ## Set a dynamic-array formula (`cm="1"` plus `ref`).
  cell.arrayFormula = f
  let sheet = cell.sheet
  var v = sheet.modelOf().cell(cell.row - 1, cell.col - 1)
  v.formulaArray = true
  v.formulaRef = range
  v.dynamicArray = true
  sheet.modelOf().setCell(cell.row - 1, cell.col - 1, v)
  sheet.ensureSheet().dirty = true

template formula*(f: string): string =
  ## Formula literal helper: `formula"SUM(A1:A3)"` is the same as the string.
  f

# ----------------------------------------------------------------------------
# Row and column presentation
# ----------------------------------------------------------------------------

type
  RowHandle* = object
    ## A row handle for setting height/visibility/outline (1-based row).
    sheet*: Sheet
    index*: int
      ## Zero-based row index.

proc row*(sheet: Sheet, r: int): RowHandle =
  ## Row by 1-based index.
  RowHandle(sheet: sheet, index: r - 1)

proc `height=`*(r: RowHandle, h: float) =
  ## Set the row height in points.
  let bs = r.sheet.ensureSheet()
  bs.document.rowOptions.mgetOrPut(r.index, XlRowOptions()).height = h
  bs.dirty = true

proc `hidden=`*(r: RowHandle, hidden: bool) =
  ## Hide or show the row.
  let bs = r.sheet.ensureSheet()
  bs.document.rowOptions.mgetOrPut(r.index, XlRowOptions()).hidden = hidden
  bs.dirty = true

proc `outlineLevel=`*(r: RowHandle, level: int) =
  ## Set the row outline level.
  let bs = r.sheet.ensureSheet()
  bs.document.rowOptions.mgetOrPut(r.index, XlRowOptions()).outlineLevel = level
  bs.dirty = true

proc `hidden=`*(c: Column, hidden: bool) =
  ## Hide or show the column.
  let bs = c.sheet.ensureSheet()
  for item in bs.document.columnWidths.mitems:
    if item.col == c.index:
      item.hidden = hidden
      bs.dirty = true
      return
  bs.document.columnWidths.add XlColumnWidth(col: c.index, hidden: hidden)
  bs.dirty = true

proc `outlineLevel=`*(c: Column, level: int) =
  ## Set the column outline level.
  let bs = c.sheet.ensureSheet()
  for item in bs.document.columnWidths.mitems:
    if item.col == c.index:
      item.outlineLevel = level
      bs.dirty = true
      return
  bs.document.columnWidths.add XlColumnWidth(col: c.index, outlineLevel: level)
  bs.dirty = true

# ----------------------------------------------------------------------------
# Structural edits
# ----------------------------------------------------------------------------

proc insertRows*(sheet: Sheet, at: int, count = 1) =
  ## Insert `count` empty rows before 1-based row `at`, rewriting formulas.
  let bs = sheet.ensureSheet()
  applyStructure(bs.document, xsiInsertRow, at, count, bs.name)
  bs.dirty = true

proc deleteRows*(sheet: Sheet, at: int, count = 1) =
  ## Delete `count` rows starting at 1-based row `at`, rewriting formulas.
  let bs = sheet.ensureSheet()
  applyStructure(bs.document, xsiDeleteRow, at, count, bs.name)
  bs.dirty = true

proc insertCols*(sheet: Sheet, at: int, count = 1) =
  ## Insert `count` empty columns before 1-based column `at`.
  let bs = sheet.ensureSheet()
  applyStructure(bs.document, xsiInsertCol, at, count, bs.name)
  bs.dirty = true

proc deleteCols*(sheet: Sheet, at: int, count = 1) =
  ## Delete `count` columns starting at 1-based column `at`.
  let bs = sheet.ensureSheet()
  applyStructure(bs.document, xsiDeleteCol, at, count, bs.name)
  bs.dirty = true

# ----------------------------------------------------------------------------
# Data validation
# ----------------------------------------------------------------------------

proc addValidation*(sheet: Sheet, validation: XlValidation) =
  ## Append a data-validation rule to the worksheet.
  let bs = sheet.ensureSheet()
  bs.document.validations.add validation
  bs.dirty = true

proc listValidation*(cells: string, source: openArray[string]): XlValidation =
  ## A list validation on `cells` drawn from a literal list of values.
  result.sqref = cells
  result.kind = xvtList
  result.showErrorMessage = true
  result.formula1 = "\"" & source.join(",") & "\""

proc listValidationRange*(cells, source: string): XlValidation =
  ## A list validation on `cells` drawn from a range/defined name.
  result.sqref = cells
  result.kind = xvtList
  result.showErrorMessage = true
  result.formula1 = (if source.len > 0 and source[0] == '=': source[1 .. ^1] else: source)

proc numberValidation*(cells: string, operator: XlValidationOperator;
                       low: string; high = ""): XlValidation =
  ## A whole/decimal validation on `cells` with the given operator.
  result.sqref = cells
  result.kind = xvtDecimal
  result.operator = operator
  result.showErrorMessage = true
  result.formula1 = low
  result.formula2 = high

# ----------------------------------------------------------------------------
# Conditional formatting
# ----------------------------------------------------------------------------

proc conditionalFormat*(sheet: Sheet, sqref: string,
                        rules: openArray[XlCfRuleSpec]) =
  ## Add a `<conditionalFormatting>` block applying `rules` to `sqref`.
  let bs = sheet.ensureSheet()
  bs.document.conditionalFormats.add (sqref: sqref, rules: @rules)
  bs.dirty = true

proc cellIsRule*(operator: XlCfOp, formula: string, dxfId: int,
                 priority = 0): XlCfRuleSpec =
  ## A `cellIs` comparison rule.
  XlCfRuleSpec(kind: xcfkCellIs, operator: operator, formulas: @[formula],
               dxfId: dxfId, priority: priority)

proc expressionRule*(formula: string, dxfId: int, priority = 0): XlCfRuleSpec =
  ## An `expression` rule.
  XlCfRuleSpec(kind: xcfkExpression, formulas: @[formula], dxfId: dxfId,
               priority: priority)

proc colorScaleRule*(minV, midV, maxV: string,
                     minColor, midColor, maxColor: string,
                     priority = 0): XlCfRuleSpec =
  ## A three-stop color scale (0/50/100 percent).
  XlCfRuleSpec(kind: xcfkColorScale, dxfId: -1, priority: priority,
    thresholds: @[XlCfThreshold(kind: xcfvMin),
                  XlCfThreshold(kind: xcfvPercent, value: midV),
                  XlCfThreshold(kind: xcfvMax)],
    colors: @[minColor, midColor, maxColor])

proc dataBarRule*(color: string, priority = 0): XlCfRuleSpec =
  ## A default min/max data bar with a single colour.
  XlCfRuleSpec(kind: xcfkDataBar, dxfId: -1, priority: priority,
    thresholds: @[XlCfThreshold(kind: xcfvMin),
                  XlCfThreshold(kind: xcfvMax)],
    colors: @[color], showValue: true)

proc iconSetRule*(name: string, priority = 0): XlCfRuleSpec =
  ## An icon set (`"3TrafficLights1"`, `"4Arrows"`, ...).
  XlCfRuleSpec(kind: xcfkIconSet, dxfId: -1, iconSet: name, priority: priority,
    thresholds: @[XlCfThreshold(kind: xcfvPercent, value: "0"),
                  XlCfThreshold(kind: xcfvPercent, value: "33"),
                  XlCfThreshold(kind: xcfvPercent, value: "67")],
    showValue: true)

# ----------------------------------------------------------------------------
# Tables
# ----------------------------------------------------------------------------

proc addTable*(sheet: Sheet, reference, name: string,
               columns: openArray[string], styleName = "TableStyleMedium9",
               showRowStripes = true) =
  ## Add a worksheet table covering `reference` (header row included).
  ##
  ## `columns` names the header cells in order. The table part and its
  ## relationship are created on save. An empty `styleName` omits
  ## `<tableStyleInfo>`.
  let bs = sheet.ensureSheet()
  var spec = XlTableSpec(name: name, reference: reference)
  for col in columns:
    spec.columns.add XlTableColumnSpec(name: col)
  spec.styleInfo = XlTableStyleSpec(name: styleName,
    showRowStripes: showRowStripes)
  bs.document.tables.add spec
  bs.dirty = true

# ----------------------------------------------------------------------------
# Comments (legacy notes)
# ----------------------------------------------------------------------------

proc addComment*(cell: Cell, text: string, author = "Author") =
  ## Attach a legacy note to `cell`. The comments and VML parts are created on
  ## save together with the `<legacyDrawing>` reference.
  let sheet = cell.sheet
  let bs = sheet.ensureSheet()
  var spec = XlCommentSpec(reference: cellRef((cell.row - 1, cell.col - 1)),
                           author: author, text: text)
  bs.document.comments.add spec
  bs.dirty = true

# ----------------------------------------------------------------------------
# Images
# ----------------------------------------------------------------------------

proc addImage*(sheet: Sheet, cell: Cell, data: string,
               width = 0'i64, height = 0'i64, name = "",
               description = "") =
  ## Anchor a picture to the top-left of `cell` with a one-cell anchor.
  ##
  ## `width`/`height` are EMU extents; 0 derives them from the image header at
  ## 96 DPI. The drawing, media and relationship parts are created on save.
  let bs = sheet.ensureSheet()
  var spec = XlImageSpec(data: data, name: name, description: description,
    fromRow: cell.row - 1, fromCol: cell.col - 1,
    width: width, height: height)
  bs.document.images.add spec
  bs.dirty = true

proc addImage*(sheet: Sheet, at: string, data: string,
               width = 0'i64, height = 0'i64, name = "",
               description = "") =
  ## Anchor a picture to the cell named by `at` (e.g. `"B2"`).
  var row, col: int
  # Parse a plain A1 reference.
  var i = 0
  var c = 0
  while i < at.len and at[i] in {'A' .. 'Z'}:
    c = c * 26 + (ord(at[i]) - ord('A') + 1)
    inc i
  var r = 0
  while i < at.len and at[i] in {'0' .. '9'}:
    r = r * 10 + (ord(at[i]) - ord('0'))
    inc i
  sheet.addImage(Cell(sheet: sheet, row: r, col: c), data, width, height,
                 name, description)

# ----------------------------------------------------------------------------
# Document properties
# ----------------------------------------------------------------------------

proc setProperties*(wb: Workbook, properties: XlDocProperties) =
  ## Replace the document's core/extended/custom properties; written on save.
  var props = properties
  props.touched = true
  wb.doc.properties = props

proc setTitle*(wb: Workbook, title: string) =
  ## Set the core `dc:title` property.
  wb.doc.properties.title = title
  wb.doc.properties.touched = true

proc setCreator*(wb: Workbook, creator: string) =
  ## Set the core `dc:creator` property.
  wb.doc.properties.creator = creator
  wb.doc.properties.touched = true

proc addCustomProperty*(wb: Workbook, name: string, value: string,
                        kind = xdpText) =
  ## Add a custom property; written to `docProps/custom.xml` on save.
  wb.doc.properties.custom.add XlDocProperty(name: name, kind: kind,
                                                value: value)
  wb.doc.properties.touched = true

# ----------------------------------------------------------------------------
# Protection
# ----------------------------------------------------------------------------

proc protectSheet*(sheet: Sheet, password = "",
                   allowFormatting = false, allowSorting = false,
                   allowAutoFilter = false) =
  ## Protect the sheet. With a `password`, the legacy XOR hash is stored so Excel
  ## accepts it; the `allow*` flags unprotect the matching operations.
  var spec = XlSheetProtectionSpec(sheet: true)
  if password.len > 0:
    spec.password = legacyPasswordHash(password)
  spec.formatCells = allowFormatting
  spec.formatColumns = allowFormatting
  spec.formatRows = allowFormatting
  spec.sort = allowSorting
  spec.autoFilter = allowAutoFilter
  let bs = sheet.ensureSheet()
  bs.document.protection = spec
  bs.dirty = true

proc unprotectSheet*(sheet: Sheet) =
  ## Remove sheet protection.
  let bs = sheet.ensureSheet()
  bs.document.protection = XlSheetProtectionSpec(sheet: false)
  bs.dirty = true

proc protectWorkbook*(wb: Workbook, password = "",
                      lockStructure = true, lockWindows = false) =
  ## Protect the workbook structure (and optionally windows).
  var spec = XlWorkbookProtectionSpec(lockStructure: lockStructure,
                                      lockWindows: lockWindows)
  if password.len > 0:
    spec.password = legacyPasswordHash(password)
  wb.doc.workbookProtection = spec
  wb.doc.protectWorkbook = true

# ----------------------------------------------------------------------------
# Row/column presentation getters and collapsed flags
# ----------------------------------------------------------------------------

proc `collapsed=`*(r: RowHandle, collapsed: bool) =
  ## Collapse or expand the row's outline group.
  let bs = r.sheet.ensureSheet()
  bs.document.rowOptions.mgetOrPut(r.index, XlRowOptions()).collapsed = collapsed
  bs.dirty = true

proc `outlineLevel`*(r: RowHandle): int =
  ## The row's outline level (0 when unset).
  let bs = r.sheet.ensureSheet()
  if r.index in bs.document.rowOptions: bs.document.rowOptions[r.index].outlineLevel
  else: 0

proc `collapsed`*(r: RowHandle): bool =
  ## Whether the row's outline group is collapsed.
  let bs = r.sheet.ensureSheet()
  if r.index in bs.document.rowOptions: bs.document.rowOptions[r.index].collapsed
  else: false

proc `hidden`*(r: RowHandle): bool =
  ## Whether the row is hidden.
  let bs = r.sheet.ensureSheet()
  if r.index in bs.document.rowOptions: bs.document.rowOptions[r.index].hidden
  else: false

proc columnOptions(c: Column): var XlColumnWidth =
  ## The mutable column record for `c` (created on demand).
  let bs = c.sheet.ensureSheet()
  for item in bs.document.columnWidths.mitems:
    if item.col == c.index:
      return item
  bs.document.columnWidths.add XlColumnWidth(col: c.index)
  bs.document.columnWidths[^1]

proc `collapsed=`*(c: Column, collapsed: bool) =
  ## Collapse or expand the column's outline group.
  columnOptions(c).collapsed = collapsed
  c.sheet.ensureSheet().dirty = true

proc `outlineLevel`*(c: Column): int =
  ## The column's outline level (0 when unset).
  let bs = c.sheet.ensureSheet()
  for item in bs.document.columnWidths:
    if item.col == c.index: return item.outlineLevel
  0

proc `collapsed`*(c: Column): bool =
  ## Whether the column's outline group is collapsed.
  let bs = c.sheet.ensureSheet()
  for item in bs.document.columnWidths:
    if item.col == c.index: return item.collapsed
  false

proc `hidden`*(c: Column): bool =
  ## Whether the column is hidden.
  let bs = c.sheet.ensureSheet()
  for item in bs.document.columnWidths:
    if item.col == c.index: return item.hidden
  false

proc put*(r: Range, values: openArray[Value]) =
  ## Write `values` into the range row-major, one per cell.
  var i = 0
  for row in r.firstRow .. r.lastRow:
    for col in r.firstCol .. r.lastCol:
      if i < values.len:
        Cell(sheet: r.sheet, row: row, col: col)[] = values[i]
        inc i

proc protectSheet*(sheet: Sheet, spec: XlSheetProtectionSpec) =
  ## Protect the sheet using a full `<sheetProtection>` spec.
  let bs = sheet.ensureSheet()
  bs.document.protection = spec
  bs.dirty = true

proc protectWorkbook*(wb: Workbook, spec: XlWorkbookProtectionSpec) =
  ## Protect the workbook using a full `<workbookProtection>` spec.
  wb.doc.workbookProtection = spec
  wb.doc.protectWorkbook = true

# ----------------------------------------------------------------------------
# Used range and merges (read access)
# ----------------------------------------------------------------------------

proc usedBounds*(sheet: Sheet): tuple[rows, cols: int] =
  ## The last used 1-based row and column (0, 0 when the sheet is empty).
  let model = sheet.modelOf()
  var maxRow = 0
  var maxCol = 0
  for row in model.rows:
    maxRow = max(maxRow, row + 1)
    for item in model.rowData[row].cells:
      maxCol = max(maxCol, item.col + 1)
  (maxRow, maxCol)

proc merges*(sheet: Sheet): seq[string] =
  ## The merged A1 ranges of the sheet.
  sheet.ensureSheet().document.merges

proc copy*(sheet: Sheet, name: string): Sheet =
  ## Copy the sheet's cells, merges and layout into a new sheet `name`.
  ## Drawings, comments and tables are not copied.
  let bs = sheet.ensureSheet()
  discard sheet.book.doc.copySheetDocument(bs, name)
  Sheet(book: sheet.book, index: sheet.book.doc.sheets.len - 1)
