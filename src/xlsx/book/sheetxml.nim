#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Worksheet XML load/serialize for the editor.
##
## A worksheet part is split at its `<sheetData>` element. Everything before and
## after it (sheet properties, views, columns, merges, validations, tables,
## drawing links, extensions, ...) is preserved **verbatim**, so editing cell
## data never loses or reorders unknown content. Only the `<sheetData>` body is
## parsed into an `XlsxSheetModel` and regenerated from it.
##
## Byte-identity of an untouched workbook is guaranteed upstream by the OPC
## layer: a sheet part is only rewritten when the editor marks it dirty.

import std/[algorithm, strutils, tables, times]
import ./features
import ../core/refs
import ../formula/refs
import ../xmlio/tokenizer
import ../writer/numbers
import ./model

const DocumentRelationshipsUri =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

export model, features

type
  XlsxColumnWidth* = object
    ## A column format set by the editor.
    col*: int
      ## Zero-based column index.
    width*: float
      ## Width in character units; 0 when only visibility/outline is set.
    hidden*: bool
      ## Whether the column is hidden.
    outlineLevel*: int
      ## Outline level (0..7), or 0 for none.
    collapsed*: bool
      ## Whether the outline group is collapsed.

  XlsxRowOptions* = object
    ## Presentation options for a row set by the editor.
    height*: float
      ## Height in points; 0 leaves the default.
    hidden*: bool
      ## Whether the row is hidden.
    outlineLevel*: int
      ## Outline level (0..7), or 0 for none.
    collapsed*: bool
      ## Whether the outline group is collapsed.

  XlsxSheetDocument* = object
    ## A worksheet part split into its preserved frame and parsed cell data.
    prefix*: string
      ## Raw bytes up to and including the `<sheetData ...>` opening tag.
    suffix*: string
      ## Raw bytes from `</sheetData>` to the end of the part.
    model*: XlsxSheetModel
      ## Parsed cell data.
    hasSheetData*: bool
      ## Whether the part contained a `<sheetData>` element.
    merges*: seq[string]
      ## A1 ranges merged by the editor (written as `<mergeCells>`).
    freezeRows*, freezeCols*: int
      ## Frozen rows/columns (written as a `<pane>` in `<sheetView>`).
    columnWidths*: seq[XlsxColumnWidth]
      ## Column formats set by the editor (written as `<cols>`).
    rowOptions*: Table[int, XlsxRowOptions]
      ## Row presentation options by zero-based row (written as `<row ...>`).
    validations*: seq[XlsxValidation]
      ## Data-validation rules (written as `<dataValidations>`).
    conditionalFormats*: seq[tuple[sqref: string, rules: seq[XlsxCfRuleSpec]]]
      ## Conditional-formatting blocks (written as `<conditionalFormatting>`).
    tables*: seq[XlsxTableSpec]
      ## Worksheet tables (written as `<tableParts>`).
    comments*: seq[XlsxCommentSpec]
      ## Legacy notes (written as a comments part + `<legacyDrawing>`).
    legacyRId*: string
      ## Relationship id assigned to the VML drawing for `<legacyDrawing>`.
    images*: seq[XlsxImageSpec]
      ## Pictures (written as a drawing part + `<drawing>`).
    protection*: SheetProtection
      ## Sheet protection (written as `<sheetProtection>`).
    drawingRId*: string
      ## Relationship id assigned to the drawing part for `<drawing>`.
    hasSheetViews*: bool
      ## The original prefix already contains `<sheetViews>`.
    hasCols*: bool
      ## The original prefix already contains `<cols>`.
    hasMergeCells*: bool
      ## The original suffix already contains `<mergeCells>`.
    mergesDirty*: bool
      ## The editor changed merges; the suffix `<mergeCells>` is rebuilt.
    suffixEdits*: seq[XlsxRefEdit]
      ## Structural edits (in order) to apply to A1 refs in the suffix
      ## (validations, conditional formatting, tables, ...). Empty means none.

# ----------------------------------------------------------------------------
# Attribute helpers
# ----------------------------------------------------------------------------

proc sliceEquals(slice: XlsxSlice, value: string): bool {.inline.} =
  if slice.len != value.len:
    return false
  for i in 0 ..< value.len:
    if slice.data[i] != byte(value[i]):
      return false
  true

proc localIs(token: XlsxXmlToken, name: string): bool {.inline.} =
  sliceEquals(token.localName, name)

proc attrString(token: XlsxXmlToken, name: string): string =
  for attr in token.attrs:
    if sliceEquals(attr.localName, name):
      return attr.value.sliceString
  ""

proc attrInt(token: XlsxXmlToken, name: string, default: int): int =
  let value = token.attrString(name)
  if value.len == 0:
    return default
  try:
    parseInt(value)
  except ValueError:
    default

proc parseFloatOrZero(value: string): float =
  if value.len == 0:
    return 0.0
  try:
    parseFloat(value)
  except ValueError:
    0.0

proc parseIntOrMinus1(value: string): int =
  if value.len == 0:
    return -1
  try:
    parseInt(value)
  except ValueError:
    -1

proc isoDateToSerial(text: string): float =
  ## Convert an ISO-8601 date (`YYYY-MM-DD`, optional time) to an Excel serial.
  ## Applies the 1900 leap-year convention (serials below 60 shift one day).
  ## Returns -1 when `text` is not an ISO date.
  let t = text.strip
  if t.len < 10: return -1.0
  try:
    let y = parseInt(t[0 .. 3])
    let mo = parseInt(t[5 .. 6])
    let da = parseInt(t[8 .. 9])
    var extra = 0.0
    if t.len >= 19 and t[10] in {'T', ' '}:
      let hh = parseInt(t[11 .. 12])
      let mi = parseInt(t[14 .. 15])
      let ss = parseInt(t[17 .. 18])
      extra = (hh.float * 3600 + mi.float * 60 + ss.float) / 86400.0
    let dt = dateTime(y, Month(mo), da, 0, 0, 0, 0, utc())
    let unix = dt.toTime.toUnixFloat
    var serial = unix / 86400.0 + 25569.0
    if serial < 60: serial += 1.0
    serial + extra
  except CatchableError:
    -1.0

proc parseA1(value: string): tuple[row, col: int] =
  ## Minimal A1 parser for cell `r` attributes (`C5` -> row 4, col 2).
  var i = 0
  var col = 0
  while i < value.len and value[i] in {'A'..'Z', 'a'..'z'}:
    col = col * 26 + (ord(value[i].toUpperAscii) - ord('A') + 1)
    inc i
  var row = 0
  while i < value.len and value[i] in {'0'..'9'}:
    row = row * 10 + (ord(value[i]) - ord('0'))
    inc i
  (row - 1, col - 1)

# ----------------------------------------------------------------------------
# Splitting the part frame
# ----------------------------------------------------------------------------

proc findSheetDataOpen(xml: string): int =
  ## Byte offset of the `<prefix:sheetData` opening tag, or -1.
  var i = 0
  while true:
    let p = xml.find("sheetData", i)
    if p < 0:
      return -1
    var start = p
    while start > 0 and xml[start - 1] != '<':
      dec start
    if start > 0 and start - 1 >= 0 and xml[start - 1] == '<':
      if xml[start] != '/':
        return start - 1
    i = p + "sheetData".len
  -1

proc findCloseTag(xml: string, startAt: int): int =
  ## Byte offset of the matching `</...sheetData>` closing tag, or -1.
  var i = startAt
  while true:
    let p = xml.find("</", i)
    if p < 0:
      return -1
    let tagEnd = xml.find('>', p)
    if tagEnd < 0:
      return -1
    let name = xml[p + 2 ..< tagEnd]
    if name == "sheetData" or name.endsWith(":sheetData"):
      return p
    i = tagEnd + 1
  -1

proc splitSheetData*(xml: string):
    tuple[prefix, body, suffix: string, ok: bool] =
  ## Split `xml` at `<sheetData>`; `body` excludes the tags.
  let open = findSheetDataOpen(xml)
  if open < 0:
    return (xml, "", "", false)
  let openEnd = xml.find('>', open)
  if openEnd < 0:
    return (xml, "", "", false)
  if xml[openEnd - 1] == '/':
    # Self-closing `<sheetData/>`: normalize to an open/close pair so the
    # serializer can inject the rebuilt body between them.
    let openTag = xml[open ..< openEnd - 1] & ">"
    return (xml[0 ..< open] & openTag, "", xml[openEnd + 1 .. ^1], true)
  let close = findCloseTag(xml, openEnd + 1)
  if close < 0:
    return (xml, "", "", false)
  let closeEnd = xml.find('>', close)
  (xml[0 .. openEnd], xml[openEnd + 1 ..< close], xml[closeEnd + 1 .. ^1], true)

# ----------------------------------------------------------------------------
# Parsing `<sheetData>`
# ----------------------------------------------------------------------------

proc parseBody(body: string, model: XlsxSheetModel) =
  var tok = newXmlTokenizer()
  tok.addChunk(body, final = true)
  var
    row = 0
    nextRow = 0
    col = -1
    lastCol = -1
    inCell = false
    inValue = false
    inFormula = false
    inInline = false
    cellKind = xckNumber
    cellStyle = 0
    cellRef = ""
    numberText = ""
    formulaText = ""
    formulaArray = false
    formulaRef = ""
    dynamic = false
    inlineText = ""

  while true:
    let token = tok.next()
    case token.kind
    of xtEof:
      break
    of xtNeedMore:
      continue
    of xtStart:
      if token.localIs("row"):
        row = token.attrInt("r", nextRow + 1) - 1
        if row < 0:
          row = nextRow
        nextRow = row + 1
        lastCol = -1
      elif token.localIs("c"):
        inCell = true
        let cellType = token.attrString("t")
        cellStyle = token.attrInt("s", 0)
        cellRef = token.attrString("r")
        if cellRef.len > 0:
          col = parseA1(cellRef).col
        else:
          col = lastCol + 1
        lastCol = col
        cellKind =
          case cellType
          of "s": xckSharedString
          of "inlineStr": xckInlineString
          of "str": xckInlineString
          of "b": xckBoolean
          of "e": xckError
          of "d": xckDate
          else: xckNumber
        numberText = ""
        formulaText = ""
        formulaArray = false
        formulaRef = ""
        dynamic = token.attrString("cm") == "1"
        inlineText = ""
      elif inCell and token.localIs("f"):
        inFormula = true
        formulaText = ""
        formulaArray = token.attrString("t") == "array"
        formulaRef = token.attrString("ref")
      elif inCell and token.localIs("v"):
        inValue = true
        numberText = ""
      elif inCell and token.localIs("is"):
        inInline = true
    of xtText, xtCData:
      if inValue:
        numberText.add token.text.sliceString
      elif inFormula:
        formulaText.add token.text.sliceString
      elif inInline:
        inlineText.add token.text.sliceString
    of xtEnd:
      if token.localIs("v"):
        inValue = false
      elif token.localIs("f"):
        inFormula = false
      elif token.localIs("is"):
        inInline = false
      elif token.localIs("c") and inCell:
        inCell = false
        var value = XlsxCellValue(kind: cellKind, style: cellStyle, stringIndex: -1)
        case cellKind
        of xckSharedString:
          value.stringIndex = parseIntOrMinus1(numberText)
        of xckNumber:
          value.number = parseFloatOrZero(numberText)
        of xckBoolean:
          value.boolean = numberText == "1"
        of xckInlineString:
          value.text = if inlineText.len > 0: inlineText else: numberText
        of xckError:
          value.text = numberText
        of xckDate:
          # `t="d"` stores an ISO-8601 date in <v>; convert to an Excel serial.
          let serial = isoDateToSerial(numberText)
          if serial >= 0:
            value.number = serial
          else:
            value.kind = xckInlineString
            value.text = numberText
        of xckEmpty:
          discard
        value.formula = formulaText
        value.formulaArray = formulaArray
        value.formulaRef = formulaRef
        value.dynamicArray = dynamic
        model.setCell(row, col, value)
    else:
      discard

# ----------------------------------------------------------------------------
# Load
# ----------------------------------------------------------------------------

proc findLocalTag(xml, local: string, startAt: int): int =
  ## Offset of the next `<[prefix:]local` opening tag at/after `startAt`, or -1.
  var i = startAt
  while true:
    let lt = xml.find('<', i)
    if lt < 0: return -1
    var j = lt + 1
    while j < xml.len and (xml[j] in {'a'..'z', 'A'..'Z', '_', ':'}):
      inc j
    let name = xml[lt + 1 ..< j]
    let localName = if ':' in name: name[name.rfind(':') + 1 .. ^1] else: name
    if localName == local:
      return lt
    i = lt + 1

proc tagAttr(tag, name: string): string =
  ## The value of `name="..."` in `tag`, or "".
  let at = tag.find(name & "=\"")
  if at < 0: return ""
  let start = at + name.len + 2
  let stop = tag.find('"', start)
  if stop <= start: return ""
  tag[start ..< stop]

proc tagAttrFloat(tag, name: string, default: float): float =
  let v = tagAttr(tag, name)
  if v.len == 0: return default
  try: parseFloat(v) except ValueError: default

proc tagAttrInt(tag, name: string, default: int): int =
  let v = tagAttr(tag, name)
  if v.len == 0: return default
  try: parseInt(v) except ValueError: default

proc parseCols(doc: var XlsxSheetDocument, prefix: string) =
  ## Collect `<col>` formats from the prefix.
  var i = 0
  while true:
    let p = findLocalTag(prefix, "col", i)
    if p < 0: break
    let gt = prefix.find('>', p)
    if gt < 0: break
    let tag = prefix[p .. gt]
    i = gt + 1
    let minCol = tagAttrInt(tag, "min", 1)
    let maxCol = tagAttrInt(tag, "max", minCol)
    if minCol < 1 or maxCol > 16384: continue
    let width = tagAttrFloat(tag, "width", 0.0)
    let hidden = tagAttr(tag, "hidden") == "1"
    let outline = tagAttrInt(tag, "outlineLevel", 0)
    let collapsed = tagAttr(tag, "collapsed") == "1"
    let effWidth = if tag.contains("customWidth"): width else: 0.0
    for col in minCol .. maxCol:
      # Merge by column index; a later `<col>` for the same column wins.
      var replaced = false
      for item in doc.columnWidths.mitems:
        if item.col == col - 1:
          item = XlsxColumnWidth(col: col - 1, width: effWidth, hidden: hidden,
                               outlineLevel: outline, collapsed: collapsed)
          replaced = true
          break
      if not replaced:
        doc.columnWidths.add XlsxColumnWidth(col: col - 1, width: effWidth,
          hidden: hidden, outlineLevel: outline, collapsed: collapsed)

proc parseRowOptions(doc: var XlsxSheetDocument, prefix, body: string) =
  ## Collect row presentation attributes from `<row>` tags.
  for source in [prefix, body]:
    var i = 0
    while true:
      let p = findLocalTag(source, "row", i)
      if p < 0: break
      let gt = source.find('>', p)
      if gt < 0: break
      let tag = source[p .. gt]
      i = gt + 1
      let r = tagAttrInt(tag, "r", 0)
      if r < 1: continue
      let height = tagAttrFloat(tag, "ht", 0.0)
      let hidden = tagAttr(tag, "hidden") == "1"
      let outline = tagAttrInt(tag, "outlineLevel", 0)
      let collapsed = tagAttr(tag, "collapsed") == "1"
      if height > 0 or hidden or outline > 0 or collapsed:
        doc.rowOptions[r - 1] = XlsxRowOptions(height: height, hidden: hidden,
          outlineLevel: outline, collapsed: collapsed)

proc parseMerges(doc: var XlsxSheetDocument, suffix: string) =
  ## Collect merged ranges from `<mergeCells>` in the suffix.
  let open = suffix.find("<mergeCells")
  if open < 0: return
  let close = suffix.find("</mergeCells>", open)
  if close < 0: return
  var i = open
  while true:
    let p = suffix.find("<mergeCell ", i)
    if p < 0 or p > close: break
    let gt = suffix.find('>', p)
    if gt < 0: break
    let tag = suffix[p .. gt]
    let at = tag.find("ref=\"")
    if at >= 0:
      let start = at + "ref=\"".len
      let stop = tag.find('"', start)
      if stop > start:
        doc.merges.add tag[start ..< stop]
    i = gt + 1

proc parseSheetXml*(xml: string): XlsxSheetDocument =
  ## Parse a worksheet part into its frame and cell model.
  let (prefix, body, suffix, ok) = splitSheetData(xml)
  result.prefix = prefix
  result.suffix = suffix
  result.hasSheetData = ok
  result.model = newSheetModel()
  result.hasSheetViews = prefix.contains("<sheetViews")
  result.hasCols = prefix.contains("<cols")
  result.hasMergeCells = suffix.contains("<mergeCells")
  if ok and body.len > 0:
    parseBody(body, result.model)
  if result.hasCols:
    parseCols(result, prefix)
  parseRowOptions(result, prefix, body)
  parseMerges(result, suffix)

# ----------------------------------------------------------------------------
# Serialization
# ----------------------------------------------------------------------------

proc escapeText(result: var string, value: string) =
  for c in value:
    case c
    of '&': result.add "&amp;"
    of '<': result.add "&lt;"
    of '>': result.add "&gt;"
    else: result.add c

proc escapeAttr(result: var string, value: string) =
  for c in value:
    case c
    of '&': result.add "&amp;"
    of '<': result.add "&lt;"
    of '>': result.add "&gt;"
    of '"': result.add "&quot;"
    else: result.add c

iterator rowCells(model: XlsxSheetModel, row: int): (int, XlsxCellValue) =
  ## Yield `(col, cell)` for one row, or nothing when it has no cells.
  if row in model.rowData:
    for item in model.rowData[row].cells:
      yield (item.col, item.value)

proc rowAttrs(opts: Table[int, XlsxRowOptions], row: int): string =
  ## Serialize `<row>` presentation attributes for `row`.
  if row in opts:
    let o = opts[row]
    if o.height > 0:
      result.add " ht=\"" & $o.height & "\" customHeight=\"1\""
    if o.hidden:
      result.add " hidden=\"1\""
    if o.outlineLevel > 0:
      result.add " outlineLevel=\"" & $o.outlineLevel & "\""
    if o.collapsed:
      result.add " collapsed=\"1\""

proc serializeBody*(model: XlsxSheetModel,
                    rowOptions: Table[int, XlsxRowOptions] =
                      initTable[int, XlsxRowOptions]()): string =
  ## Serialize `model` as a `<sheetData>` body, rebuilt from scratch, with any
  ## per-row presentation attributes in `rowOptions`.
  # Merge rows that have cells with rows that only carry presentation options,
  # in ascending order.
  var rowSet = initTable[int, bool]()
  for row in model.rowData.keys:
    rowSet[row] = true
  for row in rowOptions.keys:
    rowSet[row] = true
  var rows: seq[int]
  for row in rowSet.keys:
    rows.add row
  rows.sort()
  var open = false
  for row in rows:
    if open:
      result.add "</row>"
    result.add "<row r=\""
    result.add $(row + 1)
    result.add '"'
    result.add rowAttrs(rowOptions, row)
    result.add ">"
    open = true
    for col, cell in model.rowCells(row):
      result.add "<c r=\""
      result.add cellRef((row, col))
      result.add '"'
      if cell.style > 0:
        result.add " s=\""
        result.add $cell.style
        result.add '"'
      case cell.kind
      of xckSharedString:
        result.add " t=\"s\""
      of xckInlineString:
        result.add " t=\"inlineStr\""
      of xckBoolean:
        result.add " t=\"b\""
      of xckError:
        result.add " t=\"e\""
      else:
        discard
      if cell.dynamicArray:
        result.add " cm=\"1\""
      result.add ">"
      if cell.formula.len > 0:
        result.add "<f"
        if cell.formulaArray:
          result.add " t=\"array\""
          if cell.formulaRef.len > 0:
            result.add " ref=\""
            result.escapeAttr(cell.formulaRef)
            result.add '"'
        result.add ">"
        result.escapeText(cell.formula)
        result.add "</f>"
      case cell.kind
      of xckSharedString:
        result.add "<v>"
        result.add $cell.stringIndex
        result.add "</v>"
      of xckInlineString:
        result.add "<is><t"
        if cell.text.len > 0 and cell.text[0] in {' ', '\t', '\n'}:
          result.add " xml:space=\"preserve\""
        result.add ">"
        result.escapeText(cell.text)
        result.add "</t></is>"
      of xckBoolean:
        result.add "<v>"
        result.add(if cell.boolean: "1" else: "0")
        result.add "</v>"
      of xckError:
        result.add "<v>"
        result.escapeText(cell.text)
        result.add "</v>"
      of xckNumber, xckDate:
        result.add "<v>"
        # Excel writes integral values without a decimal point ("1", not "1.0").
        if cell.number == cell.number.int.float and abs(cell.number) < 1e15:
          result.add formatInteger(cell.number.int64)
        else:
          result.appendNumber(cell.number)
        result.add "</v>"
      of xckEmpty:
        discard
      result.add "</c>"
  if open:
    result.add "</row>"

proc dimensionXml(doc: XlsxSheetDocument): string =
  ## `<dimension>` for the used range, or "" when empty and none set.
  var
    maxRow = -1
    maxCol = -1
    minRow = int.high
    minCol = int.high
  for row in doc.model.rowData.keys:
    minRow = min(minRow, row)
    maxRow = max(maxRow, row)
    for item in doc.model.rowData[row].cells:
      minCol = min(minCol, item.col)
      maxCol = max(maxCol, item.col)
  for row in doc.rowOptions.keys:
    minRow = min(minRow, row)
    maxRow = max(maxRow, row)
  if maxRow < 0 and maxCol < 0:
    return ""
  if minRow == int.high: minRow = 0
  if minCol == int.high: minCol = 0
  let first = cellRef((minRow, minCol))
  let last = cellRef((maxRow, maxCol))
  result = "<dimension ref=\"" & first & (if first != last: ":" & last else: "") &
    "\"/>"

proc paneXml(doc: XlsxSheetDocument): string =
  ## `<sheetViews>` fragment for frozen panes, or "" when nothing is frozen.
  if doc.freezeRows <= 0 and doc.freezeCols <= 0:
    return ""
  var attrs = ""
  if doc.freezeCols > 0:
    attrs.add " xSplit=\"" & $doc.freezeCols & "\""
  if doc.freezeRows > 0:
    attrs.add " ySplit=\"" & $doc.freezeRows & "\""
  let topLeft = cellRef((doc.freezeRows, doc.freezeCols))
  attrs.add " topLeftCell=\"" & topLeft & "\""
  let activePane =
    if doc.freezeRows > 0 and doc.freezeCols > 0: "bottomRight"
    elif doc.freezeRows > 0: "bottomLeft"
    else: "topRight"
  attrs.add " activePane=\"" & activePane & "\" state=\"frozen\""
  "<sheetViews><sheetView workbookViewId=\"0\"><pane" & attrs &
    "/></sheetView></sheetViews>"

proc colsXml(doc: XlsxSheetDocument): string =
  ## `<cols>` fragment for editor-set column widths, or "".
  if doc.columnWidths.len == 0:
    return ""
  result = "<cols>"
  for item in doc.columnWidths:
    let n = $(item.col + 1)
    result.add "<col min=\"" & n & "\" max=\"" & n & "\""
    if item.width > 0:
      result.add " width=\"" & $item.width & "\" customWidth=\"1\""
    if item.hidden:
      result.add " hidden=\"1\""
    if item.outlineLevel > 0:
      result.add " outlineLevel=\"" & $item.outlineLevel & "\""
    if item.collapsed:
      result.add " collapsed=\"1\""
    result.add "/>"
  result.add "</cols>"

proc mergesXml(doc: XlsxSheetDocument): string =
  ## `<mergeCells>` fragment for editor-set merges, or "".
  if doc.merges.len == 0:
    return ""
  result = "<mergeCells count=\"" & $doc.merges.len & "\">"
  for rng in doc.merges:
    result.add "<mergeCell ref=\""
    result.escapeAttr(rng)
    result.add "\"/>"
  result.add "</mergeCells>"

proc rewriteAttrRefs(text: string, attr: string, edit: XlsxRefEdit): string =
  ## Rewrite the A1 references inside every `attr="..."` value in `text`. The
  ## attribute name must be preceded by whitespace so `ref` does not match
  ## inside `sqref`.
  result = newStringOfCap(text.len)
  var i = 0
  let needle = " " & attr & "=\""
  while i < text.len:
    let p = text.find(needle, i)
    if p < 0:
      result.add text[i .. ^1]
      break
    result.add text[i ..< p + needle.len]
    let start = p + needle.len
    let stop = text.find('"', start)
    if stop < 0:
      result.add text[start .. ^1]
      break
    result.add rewriteReference(text[start ..< stop], edit)
    result.add '"'
    i = stop + 1

proc rewriteFormulaBodies(text: string, edit: XlsxRefEdit): string =
  ## Rewrite A1 references inside `<formula>...</formula>` element bodies.
  result = newStringOfCap(text.len)
  var i = 0
  while i < text.len:
    let p = text.find("<formula>", i)
    if p < 0:
      result.add text[i .. ^1]
      break
    let start = p + "<formula>".len
    let close = text.find("</formula>", start)
    if close < 0:
      result.add text[i .. ^1]
      break
    result.add text[i ..< start]
    result.add rewriteReference(text[start ..< close], edit)
    result.add "</formula>"
    i = close + "</formula>".len

proc renderSuffix(doc: XlsxSheetDocument): string =
  ## The preserved suffix, with `<mergeCells>` rebuilt and A1 references
  ## rewritten when the editor performed a structural edit.
  result = doc.suffix
  for edit in doc.suffixEdits:
    result = rewriteAttrRefs(result, "sqref", edit)
    result = rewriteAttrRefs(result, "ref", edit)
    result = rewriteFormulaBodies(result, edit)
  if not doc.mergesDirty or not doc.hasMergeCells:
    return
  let open = result.find("<mergeCells")
  if open < 0: return
  let close = result.find("</mergeCells>", open)
  if close < 0: return
  let after = result[close + "</mergeCells>".len .. ^1]
  result = result[0 ..< open] & mergesXml(doc) & after

proc serialize*(doc: XlsxSheetDocument): string =
  ## Reassemble the worksheet: preserved prefix (with editor fragments inserted
  ## in schema order) + rebuilt `<sheetData>` + editor post-fragments + suffix.
  if not doc.hasSheetData:
    return doc.prefix & doc.suffix
  # `prefix` ends with the `<sheetData ...>` (or `<...:sheetData/>`) opening tag.
  # Locate the last "<" before the "sheetData" token so prefixed names work.
  var sdOpen = -1
  let token = doc.prefix.rfind("sheetData")
  if token >= 0:
    var start = token
    while start > 0 and doc.prefix[start - 1] != '<':
      dec start
    if start > 0:
      sdOpen = start - 1
  let head = if sdOpen < 0: doc.prefix else: doc.prefix[0 ..< sdOpen]
  let tail = if sdOpen < 0: "" else: doc.prefix[sdOpen .. ^1]
  result = head
  if not doc.prefix.contains("<dimension"):
    result.add dimensionXml(doc)
  # sheetViews comes before cols and sheetData; only inject when not present.
  if not doc.hasSheetViews:
    result.add paneXml(doc)
  if not doc.hasCols:
    result.add colsXml(doc)
  result.add tail
  result.add serializeBody(doc.model, doc.rowOptions)
  result.add "</sheetData>"
  # sheetProtection precedes mergeCells in the schema.
  if not doc.suffix.contains("<sheetProtection"):
    result.add sheetProtectionXml(doc.protection)
  # After sheetData: mergeCells goes before other suffix elements.
  if not doc.hasMergeCells:
    result.add mergesXml(doc)
  if doc.conditionalFormats.len > 0 and
     not doc.suffix.contains("<conditionalFormatting"):
    for cfBlock in doc.conditionalFormats:
      result.add conditionalFormattingXml(cfBlock.sqref, cfBlock.rules)
  if doc.validations.len > 0 and not doc.suffix.contains("<dataValidations"):
    result.add dataValidationsXml(doc.validations)
  if doc.images.len > 0 and doc.drawingRId.len > 0 and
     not doc.suffix.contains("<drawing "):
    result.add "<drawing r:id=\"" & doc.drawingRId &
      "\" xmlns:r=\"" & DocumentRelationshipsUri & "\"/>"
  if doc.comments.len > 0 and doc.legacyRId.len > 0 and
     not doc.suffix.contains("<legacyDrawing"):
    result.add "<legacyDrawing r:id=\"" & doc.legacyRId &
      "\" xmlns:r=\"" & DocumentRelationshipsUri & "\"/>"
  if doc.tables.len > 0 and not doc.suffix.contains("<tableParts"):
    result.add tablePartsXml(doc.tables)
  result.add doc.renderSuffix
