#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#====================================================================

## Sheet features for the editor: data validation first.
##
## Types and serialization live in the `book` layer (which may not import the
## streaming modules) so the editor can emit schema-ordered fragments without
## depending on the reader or writer. Formula text is `_xlfn.`-qualified the
## same way the streaming writer does it.

import std/strutils
import ../formula/future

type
  XlValidationType* = enum
    ## `<dataValidation type="...">`.
    xvtNone, xvtWhole, xvtDecimal, xvtDate, xvtTime, xvtTextLength, xvtList,
    xvtCustom

  XlValidationOperator* = enum
    ## `<dataValidation operator="...">`.
    xvoNone, xvoBetween, xvoNotBetween, xvoEqual, xvoNotEqual, xvoGreaterThan,
    xvoLessThan, xvoGreaterThanOrEqual, xvoLessThanOrEqual

  XlValidationErrorStyle* = enum
    ## `<dataValidation errorStyle="...">`.
    xvesStop, xvesWarning, xvesInformation

  XlValidation* = object
    ## A single `<dataValidation>` rule.
    sqref*: string
      ## Comma-separated A1 ranges the rule applies to (e.g. `"A1:A10"`).
    kind*: XlValidationType
      ## The validation type.
    operator*: XlValidationOperator
      ## The comparison operator (range/integer types only).
    allowBlank*: bool
      ## Allow blank cells.
    showDropDown*: bool
      ## Raw OOXML `showDropDown`; `true` suppresses the in-cell dropdown.
    showInputMessage*: bool
      ## Show the input message.
    showErrorMessage*: bool
      ## Show the error message.
    promptTitle*, prompt*: string
      ## Input-message title and text.
    errorTitle*, error*: string
      ## Error-message title and text.
    errorStyle*: XlValidationErrorStyle
      ## The error style.
    formula1*, formula2*: string
      ## Validation formulas or literals.

proc validationTypeXml(v: XlValidationType): string =
  case v
  of xvtNone: ""
  of xvtWhole: "whole"
  of xvtDecimal: "decimal"
  of xvtDate: "date"
  of xvtTime: "time"
  of xvtTextLength: "textLength"
  of xvtList: "list"
  of xvtCustom: "custom"

proc validationOperatorXml(v: XlValidationOperator): string =
  case v
  of xvoNone: ""
  of xvoBetween: "between"
  of xvoNotBetween: "notBetween"
  of xvoEqual: "equal"
  of xvoNotEqual: "notEqual"
  of xvoGreaterThan: "greaterThan"
  of xvoLessThan: "lessThan"
  of xvoGreaterThanOrEqual: "greaterThanOrEqual"
  of xvoLessThanOrEqual: "lessThanOrEqual"

proc validationErrorStyleXml(v: XlValidationErrorStyle): string =
  case v
  of xvesStop: "stop"
  of xvesWarning: "warning"
  of xvesInformation: "information"

proc addAttrText(result: var string, name, value: string) =
  if value.len == 0: return
  result.add ' '
  result.add name
  result.add "=\""
  for c in value:
    case c
    of '&': result.add "&amp;"
    of '<': result.add "&lt;"
    of '>': result.add "&gt;"
    of '"': result.add "&quot;"
    else: result.add c
  result.add '"'

proc addBoolAttr(result: var string, name: string, value: bool) =
  if value:
    result.add ' '
    result.add name
    result.add "=\"1\""

proc addEscapedText(result: var string, text: string) =
  for c in text:
    case c
    of '&': result.add "&amp;"
    of '<': result.add "&lt;"
    of '>': result.add "&gt;"
    else: result.add c

proc dataValidationXml(v: XlValidation): string =
  ## Serialize one `<dataValidation>`.
  result.add "<dataValidation"
  result.addAttrText("type", validationTypeXml(v.kind))
  result.addAttrText("operator", validationOperatorXml(v.operator))
  result.addBoolAttr("allowBlank", v.allowBlank)
  result.addBoolAttr("showDropDown", v.showDropDown)
  result.addBoolAttr("showInputMessage", v.showInputMessage)
  result.addBoolAttr("showErrorMessage", v.showErrorMessage)
  if v.errorStyle != xvesStop:
    result.addAttrText("errorStyle", validationErrorStyleXml(v.errorStyle))
  result.addAttrText("promptTitle", v.promptTitle)
  result.addAttrText("prompt", v.prompt)
  result.addAttrText("errorTitle", v.errorTitle)
  result.addAttrText("error", v.error)
  result.add " sqref=\""
  var escaped = ""
  escaped.addEscapedText(v.sqref)
  result.add escaped
  result.add '"'
  var body = ""
  if v.formula1.len > 0:
    body.add "<formula1>"
    body.addEscapedText(qualifyFormula(v.formula1))
    body.add "</formula1>"
  if v.formula2.len > 0:
    body.add "<formula2>"
    body.addEscapedText(qualifyFormula(v.formula2))
    body.add "</formula2>"
  if body.len == 0:
    result.add "/>"
  else:
    result.add ">"
    result.add body
    result.add "</dataValidation>"

proc dataValidationsXml*(items: openArray[XlValidation]): string =
  ## `<dataValidations>` for `items`, or "" when empty.
  if items.len == 0: return ""
  result = "<dataValidations count=\"" & $items.len & "\">"
  for item in items:
    result.add dataValidationXml(item)
  result.add "</dataValidations>"

# ----------------------------------------------------------------------------
# Conditional formatting
# ----------------------------------------------------------------------------

type
  XlCfKind* = enum
    ## The `type` of a `<cfRule>` the editor can create.
    xcfkCellIs, xcfkExpression, xcfkColorScale, xcfkDataBar, xcfkIconSet,
    xcfkTop10, xcfkDuplicateValues, xcfkUniqueValues

  XlCfOp* = enum
    ## The `operator` of a cellIs/text rule.
    xcfoNone, xcfoBetween, xcfoNotBetween, xcfoEqual, xcfoNotEqual,
    xcfoGreaterThan, xcfoLessThan, xcfoGreaterThanOrEqual, xcfoLessThanOrEqual

  XlCfThresholdKind* = enum
    ## The `type` of a `<cfvo>` threshold.
    xcfvMin, xcfvMax, xcfvNum, xcfvPercent, xcfvPercentile, xcfvFormula

  XlCfThreshold* = object
    ## One `<cfvo>` threshold.
    kind*: XlCfThresholdKind
    value*: string
      ## The `val` attribute; empty for `min`/`max`.

  XlCfRuleSpec* = object
    ## A single `<cfRule>` the editor can serialize.
    kind*: XlCfKind
    operator*: XlCfOp
    priority*: int
      ## 1-based priority; 0 lets the writer assign one on emission.
    dxfId*: int
      ## Differential-format index, or -1 for none.
    text*: string
      ## Text for a text-comparison rule.
    stopIfTrue*: bool
    formulas*: seq[string]
      ## `<formula>` children (cellIs/expression).
    thresholds*: seq[XlCfThreshold]
      ## `<cfvo>` children (colorScale/dataBar/iconSet).
    colors*: seq[string]
      ## ARGB colors (colorScale stops, dataBar color, ...).
    iconSet*: string
      ## Icon-set name (`"3TrafficLights1"`, ...).
    showValue*: bool
      ## `showValue` for dataBar/iconSet (default true).
    reverse*: bool
      ## `reverse` for iconSet.

proc cfKindXml(k: XlCfKind): string =
  case k
  of xcfkCellIs: "cellIs"
  of xcfkExpression: "expression"
  of xcfkColorScale: "colorScale"
  of xcfkDataBar: "dataBar"
  of xcfkIconSet: "iconSet"
  of xcfkTop10: "top10"
  of xcfkDuplicateValues: "duplicateValues"
  of xcfkUniqueValues: "uniqueValues"

proc cfOpXml(o: XlCfOp): string =
  case o
  of xcfoNone: ""
  of xcfoBetween: "between"
  of xcfoNotBetween: "notBetween"
  of xcfoEqual: "equal"
  of xcfoNotEqual: "notEqual"
  of xcfoGreaterThan: "greaterThan"
  of xcfoLessThan: "lessThan"
  of xcfoGreaterThanOrEqual: "greaterThanOrEqual"
  of xcfoLessThanOrEqual: "lessThanOrEqual"

proc cfThresholdKindXml(k: XlCfThresholdKind): string =
  case k
  of xcfvMin: "min"
  of xcfvMax: "max"
  of xcfvNum: "num"
  of xcfvPercent: "percent"
  of xcfvPercentile: "percentile"
  of xcfvFormula: "formula"

proc cfvoXml(t: XlCfThreshold): string =
  result = "<cfvo type=\"" & cfThresholdKindXml(t.kind) & "\""
  if t.value.len > 0:
    result.add " val=\""
    result.addEscapedText(t.value)
    result.add '"'
  result.add "/>"

proc cfColorXml(argb: string): string =
  "<color rgb=\"" & argb & "\"/>"

proc cfRuleXml(r: XlCfRuleSpec): string =
  result = "<cfRule type=\"" & cfKindXml(r.kind) & "\""
  if r.dxfId >= 0:
    result.add " dxfId=\"" & $r.dxfId & "\""
  if r.priority > 0:
    result.add " priority=\"" & $r.priority & "\""
  if r.operator != xcfoNone:
    result.add " operator=\"" & cfOpXml(r.operator) & "\""
  if r.text.len > 0:
    result.add " text=\""
    result.addEscapedText(r.text)
    result.add '"'
  if r.stopIfTrue:
    result.add " stopIfTrue=\"1\""
  var body = ""
  for f in r.formulas:
    body.add "<formula>"
    body.addEscapedText(qualifyFormula(f))
    body.add "</formula>"
  case r.kind
  of xcfkColorScale:
    body.add "<colorScale>"
    for t in r.thresholds: body.add cfvoXml(t)
    for c in r.colors: body.add cfColorXml(c)
    body.add "</colorScale>"
  of xcfkDataBar:
    body.add "<dataBar"
    if not r.showValue: body.add " showValue=\"0\""
    body.add ">"
    for t in r.thresholds: body.add cfvoXml(t)
    if r.colors.len > 0: body.add cfColorXml(r.colors[0])
    body.add "</dataBar>"
  of xcfkIconSet:
    body.add "<iconSet"
    if r.iconSet.len > 0: body.add " iconSet=\"" & r.iconSet & "\""
    if not r.showValue: body.add " showValue=\"0\""
    if r.reverse: body.add " reverse=\"1\""
    body.add ">"
    for t in r.thresholds: body.add cfvoXml(t)
    body.add "</iconSet>"
  else: discard
  if body.len == 0:
    result.add "/>"
  else:
    result.add ">"
    result.add body
    result.add "</cfRule>"

proc conditionalFormattingXml*(sqref: string, rules: openArray[XlCfRuleSpec]): string =
  ## One `<conditionalFormatting>` block for `sqref` and `rules`, or "".
  if rules.len == 0: return ""
  result = "<conditionalFormatting sqref=\"" & sqref & "\">"
  for r in rules:
    result.add cfRuleXml(r)
  result.add "</conditionalFormatting>"

# ----------------------------------------------------------------------------
# Tables
# ----------------------------------------------------------------------------

type
  XlTableColumnSpec* = object
    ## One `<tableColumn>`.
    name*: string
    totalsRowFunction*: string
    totalsRowLabel*: string

  XlTableStyleSpec* = object
    ## A `<tableStyleInfo>`.
    name*: string
    showFirstColumn*, showLastColumn*, showRowStripes*, showColumnStripes*: bool

  XlTableSpec* = object
    ## A worksheet table, materialized as a `tableN.xml` part on save.
    name*: string
      ## The table name (also used as the display name).
    reference*: string
      ## The A1 range the table covers, header row included.
    columns*: seq[XlTableColumnSpec]
    styleInfo*: XlTableStyleSpec
    partName*: string
      ## Assigned when the part is written; empty until then.
    relationshipId*: string
      ## Assigned when the relationship is added.

proc tableXml*(spec: XlTableSpec, id: int): string =
  ## The `tableN.xml` content for `spec` with numeric `id`.
  result = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" &
    "<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"" &
    " id=\"" & $id & "\" name=\"" & spec.name & "\" displayName=\"" &
    spec.name & "\" ref=\"" & spec.reference & "\" totalsRowShown=\"0\">" &
    "<autoFilter ref=\"" & spec.reference & "\"/>" &
    "<tableColumns count=\"" & $spec.columns.len & "\">"
  for i, col in spec.columns:
    result.add "<tableColumn id=\"" & $(i + 1) & "\" name=\"" & col.name & "\""
    if col.totalsRowFunction.len > 0:
      result.add " totalsRowFunction=\"" & col.totalsRowFunction & "\""
    if col.totalsRowLabel.len > 0:
      result.add " totalsRowLabel=\"" & col.totalsRowLabel & "\""
    result.add "/>"
  result.add "</tableColumns>"
  if spec.styleInfo.name.len > 0:
    let s = spec.styleInfo
    result.add "<tableStyleInfo name=\"" & s.name & "\" showFirstColumn=\"" &
      (if s.showFirstColumn: "1" else: "0") & "\" showLastColumn=\"" &
      (if s.showLastColumn: "1" else: "0") & "\" showRowStripes=\"" &
      (if s.showRowStripes: "1" else: "0") & "\" showColumnStripes=\"" &
      (if s.showColumnStripes: "1" else: "0") & "\"/>"
  result.add "</table>"

proc tablePartsXml*(specs: openArray[XlTableSpec]): string =
  ## `<tableParts>` fragment referencing the tables' relationship ids.
  if specs.len == 0: return ""
  result = "<tableParts count=\"" & $specs.len &
    "\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
  for spec in specs:
    result.add "<tablePart r:id=\"" & spec.relationshipId & "\"/>"
  result.add "</tableParts>"

# ----------------------------------------------------------------------------
# Legacy comments (notes)
# ----------------------------------------------------------------------------

const
  MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  DocumentRelsNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  VmlV = "urn:schemas-microsoft-com:vml"
  VmlO = "urn:schemas-microsoft-com:office:office"
  VmlX = "urn:schemas-microsoft-com:office:excel"

type
  XlCommentSpec* = object
    ## One legacy note.
    reference*: string
      ## The A1 cell the note is attached to.
    author*: string
    text*: string

proc commentPosition(reference: string): (int, int) =
  ## Zero-based (row, col) for an A1 reference, or (-1, -1) if malformed.
  var col = 0
  var row = 0
  var i = 0
  while i < reference.len and reference[i] in {'A' .. 'Z'}:
    col = col * 26 + (ord(reference[i]) - ord('A') + 1)
    inc i
  if i == 0 or i == reference.len:
    return (-1, -1)
  while i < reference.len and reference[i] in {'0' .. '9'}:
    row = row * 10 + (ord(reference[i]) - ord('0'))
    inc i
  if i != reference.len or row < 1:
    return (-1, -1)
  (row - 1, col - 1)

proc commentsXml*(items: openArray[XlCommentSpec]): string =
  ## `xl/commentsN.xml` content for `items` (one dedicated author each).
  result = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" &
    "<comments xmlns=\"" & MainNs & "\"><authors>"
  for item in items:
    result.add "<author>"
    result.addEscapedText(item.author)
    result.add "</author>"
  result.add "</authors><commentList>"
  for i, item in items:
    result.add "<comment ref=\"" & item.reference & "\" authorId=\"" & $i & "\">" &
      "<text><t>"
    result.addEscapedText(item.text)
    result.add "</t></text></comment>"
  result.add "</commentList></comments>"

proc commentShapeXml(item: XlCommentSpec, index: int): string =
  ## A default VML note shape for `item`.
  let (row, col) = commentPosition(item.reference)
  let left = 59.25 + 48.0 * float(col)
  let top = max(1.5, 15.0 * float(row) - 7.5)
  result = "<v:shape id=\"_x0000_s" & $(1026 + index) &
    "\" type=\"#_x0000_t202\" style='position:absolute;margin-left:" &
    $left & "pt;margin-top:" & $top &
    "pt;width:108pt;height:59.25pt;z-index:" & $(index + 1) &
    ";visibility:hidden' fillcolor=\"#ffffe1\" o:insetmode=\"auto\">" &
    "<v:fill color2=\"#ffffe1\"/><v:shadow color=\"black\" obscured=\"t\"/>" &
    "<v:path o:connecttype=\"none\"/><v:textbox " &
    "style='mso-direction-alt:auto'><div style='text-align:left'></div>" &
    "</v:textbox><x:ClientData ObjectType=\"Note\">" &
    "<x:MoveWithCells/><x:SizeWithCells/><x:Anchor>" &
    $(col + 1) & ", 15, " & $max(0, row - 1) & ", 2, " & $(col + 3) &
    ", 31, " & $(row + 1) & ", 1</x:Anchor><x:AutoFill>False</x:AutoFill>" &
    "<x:Row>" & $row & "</x:Row><x:Column>" & $col &
    "</x:Column></x:ClientData></v:shape>"

proc vmlDrawingXml*(items: openArray[XlCommentSpec]): string =
  ## `xl/drawings/vmlDrawingN.vml` content for `items`.
  result = "<xml xmlns:v=\"" & VmlV & "\"\n xmlns:o=\"" & VmlO &
    "\"\n xmlns:x=\"" & VmlX & "\">\n" &
    " <o:shapelayout v:ext=\"edit\">\n" &
    "  <o:idmap v:ext=\"edit\" data=\"1\"/>\n" &
    " </o:shapelayout><v:shapetype id=\"_x0000_t202\" " &
    "coordsize=\"21600,21600\" o:spt=\"202\"\n" &
    "  path=\"m,l,21600r21600,l21600,xe\">\n" &
    "  <v:stroke joinstyle=\"miter\"/>\n" &
    "  <v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/>\n" &
    " </v:shapetype>"
  for i, item in items:
    result.add commentShapeXml(item, i)
  result.add "</xml>"

# ----------------------------------------------------------------------------
# Images
# ----------------------------------------------------------------------------

const
  EmuPerPixel = 9525'i64
  DrawingNs = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
  DrawingMlNs = "http://schemas.openxmlformats.org/drawingml/2006/main"
  ImageRelsNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

type
  XlImageSpec* = object
    ## A picture anchored to one cell (one-cell anchor).
    data*: string
      ## Raw image bytes.
    mediaPart*: string
      ## Assigned `xl/media/imageN.ext` on save.
    drawingPart*: string
      ## Assigned `xl/drawings/drawingN.xml` on save.
    mediaRelId*: string
      ## Relationship id of the media inside the drawing part.
    width*, height*: int64
      ## EMU extents; 0 derives them from the image header.
    fromCol*, fromRow*: int
      ## Zero-based top-left cell.
    fromColOffset*, fromRowOffset*: int64
      ## EMU offsets within the top-left cell.
    name*, description*: string

proc imageExtension*(data: string): string =
  ## Infer a media extension from the image signature.
  if data.len >= 8 and data[0] == '\x89' and data[1] == 'P' and
     data[2] == 'N' and data[3] == 'G':
    return "png"
  if data.len >= 2 and data[0] == '\xFF' and data[1] == '\xD8':
    return "jpeg"
  if data.len >= 4 and data[0] == 'G' and data[1] == 'I' and data[2] == 'F':
    return "gif"
  if data.len >= 2 and data[0] == 'B' and data[1] == 'M':
    return "bmp"
  "png"

proc imageContentType*(ext: string): string =
  case ext
  of "png": "image/png"
  of "jpeg", "jpg": "image/jpeg"
  of "gif": "image/gif"
  of "bmp": "image/bmp"
  else: "image/png"

proc imageExtent*(extentW, extentH: int64;
                 pixelW, pixelH: int): tuple[w, h: int64] =
  ## Explicit EMU extents, or derived from pixel size at 96 DPI.
  if extentW > 0 and extentH > 0:
    return (extentW, extentH)
  (int64(pixelW) * EmuPerPixel, int64(pixelH) * EmuPerPixel)

proc imageAnchorXml(spec: XlImageSpec, id: int,
                    extent: tuple[w, h: int64]): string =
  ## One `<xdr:oneCellAnchor>` for `spec`.
  let name = if spec.name.len > 0: spec.name else: "Picture " & $id
  result = "<xdr:oneCellAnchor>" &
    "<xdr:from><xdr:col>" & $spec.fromCol & "</xdr:col><xdr:colOff>" &
    $spec.fromColOffset & "</xdr:colOff><xdr:row>" & $spec.fromRow &
    "</xdr:row><xdr:rowOff>" & $spec.fromRowOffset & "</xdr:rowOff></xdr:from>" &
    "<xdr:ext cx=\"" & $extent.w & "\" cy=\"" & $extent.h & "\"/>" &
    "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"" & $id & "\" name=\"" & name & "\""
  if spec.description.len > 0:
    result.add " descr=\"" & spec.description & "\""
  result.add "/><xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/>" &
    "</xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed=\"" &
    spec.mediaRelId & "\"/><a:stretch><a:fillRect/></a:stretch>" &
    "</xdr:blipFill><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"" &
    $extent.w & "\" cy=\"" & $extent.h & "\"/></a:xfrm>" &
    "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>" &
    "<xdr:clientData/></xdr:oneCellAnchor>"

proc imageDrawingXml*(items: openArray[(XlImageSpec, tuple[w, h: int64])]): string =
  ## `xl/drawings/drawingN.xml` content for a set of pictures.
  result = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" &
    "<xdr:wsDr xmlns:xdr=\"" & DrawingNs & "\" xmlns:a=\"" & DrawingMlNs &
    "\" xmlns:r=\"" & ImageRelsNs & "\">"
  for i, item in items:
    result.add imageAnchorXml(item[0], i + 2, item[1])
  result.add "</xdr:wsDr>"

proc imageDrawingRelsXml*(items: openArray[(string, string)]): string =
  ## `xl/drawings/_rels/drawingN.xml.rels` for `(mediaPart, relId)` pairs.
  result = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" &
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
  for item in items:
    let target = "../media/" & item[0][item[0].rfind('/') + 1 .. ^1]
    result.add "<Relationship Id=\"" & item[1] & "\" Type=\"" & ImageRelsNs &
      "/image\" Target=\"" & target & "\"/>"
  result.add "</Relationships>"

# ----------------------------------------------------------------------------
# Document properties
# ----------------------------------------------------------------------------

type
  XlDocPropertyKind* = enum
    ## The value type of a custom property.
    xdpText, xdpNumber, xdpBoolean, xdpDate

  XlDocProperty* = object
    ## One `<property>` in `docProps/custom.xml`.
    name*: string
    kind*: XlDocPropertyKind
    value*: string
      ## The value rendered as text (dates as ISO-8601).

  XlDocProperties* = object
    ## Core, extended and custom document properties.
    title*: string
    subject*: string
    creator*: string
    keywords*: string
    description*: string
    lastModifiedBy*: string
    created*: string
      ## ISO-8601 timestamp (e.g. `"2024-03-15T00:00:00Z"`).
    modified*: string
    application*: string
    company*: string
    custom*: seq[XlDocProperty]
    touched*: bool
      ## Whether any field was set (so core/app are only rewritten then).

proc xmlEscape*(s: string): string =
  ## Escape `&`, `<` and `>` for element text.
  result = newStringOfCap(s.len + 8)
  for c in s:
    case c
    of '&': result.add "&amp;"
    of '<': result.add "&lt;"
    of '>': result.add "&gt;"
    else: result.add c

proc corePropertiesXml*(p: XlDocProperties): string =
  ## `docProps/core.xml` content.
  result = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" &
    "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\"" &
    " xmlns:dc=\"http://purl.org/dc/elements/1.1/\"" &
    " xmlns:dcterms=\"http://purl.org/dc/terms/\"" &
    " xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">"
  if p.title.len > 0: result.add "<dc:title>" & xmlEscape(p.title) & "</dc:title>"
  if p.subject.len > 0: result.add "<dc:subject>" & xmlEscape(p.subject) & "</dc:subject>"
  if p.creator.len > 0: result.add "<dc:creator>" & xmlEscape(p.creator) & "</dc:creator>"
  if p.keywords.len > 0: result.add "<cp:keywords>" & xmlEscape(p.keywords) & "</cp:keywords>"
  if p.description.len > 0: result.add "<dc:description>" & xmlEscape(p.description) & "</dc:description>"
  if p.lastModifiedBy.len > 0:
    result.add "<cp:lastModifiedBy>" & xmlEscape(p.lastModifiedBy) & "</cp:lastModifiedBy>"
  if p.created.len > 0:
    result.add "<dcterms:created xsi:type=\"dcterms:W3CDTF\">" &
      xmlEscape(p.created) & "</dcterms:created>"
  if p.modified.len > 0:
    result.add "<dcterms:modified xsi:type=\"dcterms:W3CDTF\">" &
      xmlEscape(p.modified) & "</dcterms:modified>"
  result.add "</cp:coreProperties>"

proc appPropertiesXml*(p: XlDocProperties): string =
  ## `docProps/app.xml` content.
  let app = if p.application.len > 0: p.application else: "xl"
  result = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" &
    "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\">" &
    "<Application>" & xmlEscape(app) & "</Application>"
  if p.company.len > 0:
    result.add "<Company>" & xmlEscape(p.company) & "</Company>"
  result.add "</Properties>"

proc customPropertiesXml*(p: XlDocProperties): string =
  ## `docProps/custom.xml` content, or "" when there are no custom properties.
  if p.custom.len == 0: return ""
  const fmtid = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
  result = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" &
    "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\"" &
    " xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">"
  for i, item in p.custom:
    let tag = case item.kind
      of xdpText: "lpwstr"
      of xdpNumber: "r8"
      of xdpBoolean: "bool"
      of xdpDate: "date"
    result.add "<property fmtid=\"" & fmtid & "\" pid=\"" & $(i + 2) &
      "\" name=\"" & xmlEscape(item.name) & "\"><vt:" & tag & ">" &
      xmlEscape(item.value) & "</vt:" & tag & "></property>"
  result.add "</Properties>"

# ----------------------------------------------------------------------------
# Protection
# ----------------------------------------------------------------------------

import ../core/sheetprotection
import ../core/workbookprotection
export sheetprotection, workbookprotection

proc setCoreField(xml, element, value: string, insertBefore: string): string =
  ## Replace `<element>...</element>` (or a self-closing/empty form) in `xml`
  ## with a new value, or insert it before `insertBefore` when absent.
  let openPat = "<" & element
  let at = xml.find(openPat)
  if at >= 0:
    # Find the end of the opening tag; handle both <e>v</e> and <e/>.
    let gt = xml.find('>', at)
    if gt < 0: return xml
    let openTag = xml[at .. gt]
    if openTag.endsWith("/>"):
      let newTag = "<" & element & ">" & xmlEscape(value) & "</" & element & ">"
      return xml[0 ..< at] & newTag & xml[gt + 1 .. ^1]
    let closeTag = "</" & element & ">"
    let close = xml.find(closeTag, gt)
    if close < 0: return xml
    let newTag = "<" & element & ">" & xmlEscape(value) & "</" & element & ">"
    return xml[0 ..< at] & newTag & xml[close + closeTag.len .. ^1]
  let anchor = xml.find(insertBefore)
  if anchor < 0: return xml
  xml[0 ..< anchor] & "<" & element & ">" & xmlEscape(value) &
    "</" & element & ">" & xml[anchor .. ^1]

proc mergeCoreProperties*(original: string, p: XlDocProperties): string =
  ## Apply the non-empty fields of `p` to an existing `core.xml`, leaving all
  ## other elements (language, revision, contentStatus, ...) untouched.
  result = original
  if p.title.len > 0:
    result = setCoreField(result, "dc:title", p.title, "</cp:coreProperties>")
  if p.subject.len > 0:
    result = setCoreField(result, "dc:subject", p.subject, "</cp:coreProperties>")
  if p.creator.len > 0:
    result = setCoreField(result, "dc:creator", p.creator, "</cp:coreProperties>")
  if p.keywords.len > 0:
    result = setCoreField(result, "cp:keywords", p.keywords, "</cp:coreProperties>")
  if p.description.len > 0:
    result = setCoreField(result, "dc:description", p.description,
                          "</cp:coreProperties>")
  if p.lastModifiedBy.len > 0:
    result = setCoreField(result, "cp:lastModifiedBy", p.lastModifiedBy,
                          "</cp:coreProperties>")
  if p.created.len > 0:
    result = setCoreField(result, "dcterms:created", p.created,
                          "</cp:coreProperties>")
  if p.modified.len > 0:
    result = setCoreField(result, "dcterms:modified", p.modified,
                          "</cp:coreProperties>")
