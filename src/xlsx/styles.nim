#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

## Lossless access to workbook styles and theme colors (Phase 5.1a).
##
## This module works on the small XML parts of an existing package. It exposes
## `cellXfs`, `cellStyleXfs`, named cell styles, differential formats (`dxfs`),
## indexed colors and the theme color scheme. Unmodified subtrees are copied
## verbatim by the span-based DOM, and `saveStyles` asks the OPC layer to replace
## only the parts that were actually edited.
##
## runnableExamples:
##   import std/[options, os]
##   import ./core/styles
##   let path = getTempDir() / "xl-styles-example.xlsx"
##   copyFile("tests/fixtures/openpyxl/sample.xlsx", path)
##   var document = openStylesDocument(path)
##   doAssert document.cellXfCount > 0
##   doAssert document.cellStyle(0).font.name == some("Calibri")
##   doAssert document.internNumFmt("0.00") == 2
##   doAssert document.themeColors.len > 0
##   closeStyles(document)
##   removeFile(path)

import std/[options, strutils]
import ./core/styles
import ./opc
import ./writer/styles as writerStyles
import ./xmlio/spandom
export styles

type
  XlStylesError* = object of CatchableError
    ## Raised for malformed style or theme parts.

  XlStylesDocument* = ref object
    ## Editable view of `xl/styles.xml` and the workbook theme part.
    package: XlOpcPackage
    path: string
    themePath: string
    stylesDoc: XlXmlSpanDom
    themeDoc: XlXmlSpanDom
    stylesDirty: bool
    themeDirty: bool

  XlXfInfo* = object
    ## One record from `<cellXfs>` or `<cellStyleXfs>`.
    index*: int
      ## Zero-based position in the table.
    numFmtId*: int
    fontId*: int
    fillId*: int
    borderId*: int
    xfId*: int
    raw*: string
      ## Original XML of the record.

  XlNumFmtInfo* = object
    ## One number format declared in `<numFmts>`.
    id*: int
    code*: string

  XlNamedStyle* = object
    ## One record from `<cellStyles>`.
    name*: string
    xfId*: int
    builtinId*: int
    raw*: string

  XlIndexedColor* = object
    ## One ARGB value from `<colors><indexedColors>`.
    index*: int
    rgb*: string

  XlThemeColor* = object
    ## One color from the theme's `<a:clrScheme>`.
    name*: string
      ## `dk1`, `lt1`, `dk2`, `lt2`, `accent1`..`accent6`, `hlink`, `folHlink`.
    rgb*: string
      ## Six-digit hex value from `srgbClr/@val` or `sysClr/@lastClr`.

proc failStyles(message: string) {.noreturn.} =
  raise newException(XlStylesError, message)

proc attrInt(node: XlSpandomNode, name: string, default: int): int =
  if node == nil:
    return default
  let raw = node.attrValue(name)
  if raw.len == 0:
    return default
  try:
    parseInt(raw)
  except ValueError:
    default

proc elementChildren(node: XlSpandomNode): seq[XlSpandomNode] =
  if node == nil:
    return
  for child in node.children:
    if child.name.len > 0:
      result.add child

proc declaredCount(node: XlSpandomNode): int =
  let value = attrInt(node, "count", -1)
  if value >= 0:
    value
  else:
    elementChildren(node).len

proc prefixOf(name: string): string =
  let colon = name.find(':')
  if colon >= 0: name[0 .. colon] else: ""

proc qualified(doc: XlXmlSpanDom, localName: string): string =
  prefixOf(doc.root.name) & localName

proc detachSpandom(node: XlSpandomNode) =
  ## Make a node parsed from another document safe to insert here.
  ##
  ## Raw spans always refer to the source string of the DOM that parsed them.
  ## A detached node is serialized from its name, attributes and children
  ## instead, using the destination document's escaping rules.
  node.rawStart = -1
  node.rawEnd = -1
  node.dirty = true
  for child in node.children:
    child.detachSpandom()

proc findDescendant(node: XlSpandomNode, localName: string): XlSpandomNode =
  if node == nil:
    return nil
  for child in node.children:
    if child.localName == localName:
      return child
    let nested = child.findDescendant(localName)
    if nested != nil:
      return nested
  nil

proc insertBefore(parent: XlSpandomNode, child: XlSpandomNode,
                  beforeLocalName: string) =
  for index, existing in parent.children:
    if existing.localName == beforeLocalName:
      parent.children.insert(child, index)
      parent.dirty = true
      return
  parent.addChild(child)

proc appendElement(parent: XlSpandomNode, child: XlSpandomNode) =
  parent.children.add child
  parent.dirty = true

proc ensureContainer(doc: XlXmlSpanDom, localName: string): XlSpandomNode =
  result = doc.root.findChild(localName)
  if result == nil:
    result = newSpandomElement(qualified(doc, localName))
    insertBefore(doc.root, result, "extLst")

proc updateCount(node: XlSpandomNode, localName: string) =
  var count = 0
  for child in node.children:
    if child.localName == localName:
      inc count
  node.setAttr("count", $count)

proc normalizeArgb(value: string, theme = false): string =
  var hex = value.strip()
  if hex.startsWith("#"):
    hex = hex[1 .. ^1]
  if theme and hex.len == 8 and hex.startsWith("FF"):
    hex = hex[2 .. ^1]
  if not theme and hex.len == 6:
    hex = "FF" & hex
  if hex.len notin [6, 8]:
    failStyles("invalid color value: " & value)
  for ch in hex:
    if ch notin HexDigits:
      failStyles("invalid color value: " & value)
  result = hex.toUpperAscii()

proc themePartName(pkg: XlOpcPackage): string =
  for part in pkg.parts:
    if part.name.startsWith("xl/theme/") and part.name.endsWith(".xml"):
      return part.name
  ""

proc openStylesDocument*(path: string): XlStylesDocument =
  ## Open `path` and parse its style and theme parts without rewriting them.
  result = XlStylesDocument(package: openPackage(path), path: path)
  try:
    if not result.package.hasPart("xl/styles.xml"):
      failStyles("package has no xl/styles.xml")
    result.stylesDoc = parseSpandom(result.package.readPart("xl/styles.xml"))
    if result.stylesDoc.root.localName != "styleSheet":
      failStyles("xl/styles.xml root is not <styleSheet>")
    result.themePath = themePartName(result.package)
    if result.themePath.len > 0:
      result.themeDoc = parseSpandom(result.package.readPart(result.themePath))
      if result.themeDoc.root.localName != "theme":
        failStyles("theme root is not <theme>: " & result.themePath)
  except CatchableError:
    result.package.close()
    raise

proc closeStyles*(document: XlStylesDocument) =
  ## Release the package memory mapping. Calls after this one are undefined.
  document.package.close()

proc xfTable(document: XlStylesDocument, localName: string): XlSpandomNode =
  if document.stylesDoc == nil:
    return nil
  document.stylesDoc.root.findChild(localName)

proc xfs*(document: XlStylesDocument, named = false): seq[XlXfInfo] =
  ## Return `cellXfs` records, or `cellStyleXfs` records when `named` is true.
  let table = if named: document.xfTable("cellStyleXfs")
              else: document.xfTable("cellXfs")
  for index, node in elementChildren(table):
    if node.localName != "xf":
      continue
    result.add XlXfInfo(
      index: index,
      numFmtId: attrInt(node, "numFmtId", 0),
      fontId: attrInt(node, "fontId", 0),
      fillId: attrInt(node, "fillId", 0),
      borderId: attrInt(node, "borderId", 0),
      xfId: attrInt(node, "xfId", 0),
      raw: document.stylesDoc.serializeNode(node))

proc cellXfCount*(document: XlStylesDocument): int =
  ## Number of `<cellXfs>` records, including the default record.
  declaredCount(document.xfTable("cellXfs"))

proc cellStyleXfCount*(document: XlStylesDocument): int =
  ## Number of `<cellStyleXfs>` records.
  declaredCount(document.xfTable("cellStyleXfs"))

proc numFmtCount*(document: XlStylesDocument): int =
  ## Number of custom number formats.
  declaredCount(document.stylesDoc.root.findChild("numFmts"))

proc fontCount*(document: XlStylesDocument): int =
  ## Number of font records.
  declaredCount(document.stylesDoc.root.findChild("fonts"))

proc fillCount*(document: XlStylesDocument): int =
  ## Number of fill records.
  declaredCount(document.stylesDoc.root.findChild("fills"))

proc borderCount*(document: XlStylesDocument): int =
  ## Number of border records.
  declaredCount(document.stylesDoc.root.findChild("borders"))

proc namedStyles*(document: XlStylesDocument): seq[XlNamedStyle] =
  ## Named cell styles declared in `<cellStyles>`.
  let table = document.stylesDoc.root.findChild("cellStyles")
  for node in elementChildren(table):
    if node.localName != "cellStyle":
      continue
    result.add XlNamedStyle(
      name: node.attrValue("name"),
      xfId: attrInt(node, "xfId", 0),
      builtinId: attrInt(node, "builtinId", -1),
      raw: document.stylesDoc.serializeNode(node))

proc dxfs*(document: XlStylesDocument): seq[string] =
  ## Raw `<dxf>` records used by conditional formatting.
  let table = document.stylesDoc.root.findChild("dxfs")
  for node in elementChildren(table):
    if node.localName == "dxf":
      result.add document.stylesDoc.serializeNode(node)

proc dxfCount*(document: XlStylesDocument): int =
  ## Number of differential formats.
  declaredCount(document.stylesDoc.root.findChild("dxfs"))

proc indexedColors*(document: XlStylesDocument): seq[XlIndexedColor] =
  ## ARGB colors from `<colors><indexedColors>`.
  let colors = document.stylesDoc.root.findChild("colors")
  let table = if colors == nil: nil else: colors.findChild("indexedColors")
  for index, node in elementChildren(table):
    if node.localName != "rgbColor":
      continue
    let raw = node.attrValue("rgb")
    if raw.len > 0:
      result.add XlIndexedColor(index: index, rgb: normalizeArgb(raw))

proc themeColors*(document: XlStylesDocument): seq[XlThemeColor] =
  ## Colors from the workbook theme's color scheme.
  if document.themeDoc == nil:
    return
  let scheme = document.themeDoc.root.findDescendant("clrScheme")
  for child in elementChildren(scheme):
    var rgb = ""
    let direct = child.findChild("srgbClr")
    if direct != nil:
      rgb = direct.attrValue("val")
    else:
      let system = child.findChild("sysClr")
      if system != nil:
        rgb = system.attrValue("lastClr")
    if rgb.len > 0:
      result.add XlThemeColor(name: child.localName,
                              rgb: normalizeArgb(rgb, theme = true))

proc addNamedStyle*(document: XlStylesDocument, name: string, xfId: int,
                    builtinId = -1) =
  ## Append a named cell style pointing at `xfId` in `cellStyleXfs`.
  if name.len == 0:
    failStyles("named style needs a non-empty name")
  let table = ensureContainer(document.stylesDoc, "cellStyles")
  let child = newSpandomElement(qualified(document.stylesDoc, "cellStyle"))
  child.setAttr("name", name)
  child.setAttr("xfId", $xfId)
  if builtinId >= 0:
    child.setAttr("builtinId", $builtinId)
  appendElement(table, child)
  updateCount(table, "cellStyle")
  document.stylesDirty = true

proc addDxf*(document: XlStylesDocument, xml: string) =
  ## Append one raw `<dxf>` record, preserving its XML bytes.
  let fragment = parseSpandom(xml)
  if fragment.root.localName != "dxf":
    failStyles("expected a <dxf> fragment")
  fragment.root.detachSpandom()
  let table = ensureContainer(document.stylesDoc, "dxfs")
  appendElement(table, fragment.root)
  updateCount(table, "dxf")
  document.stylesDirty = true

proc setIndexedColors*(document: XlStylesDocument,
                       colors: openArray[string]) =
  ## Replace the indexed color palette with ARGB values.
  let colorsNode = ensureContainer(document.stylesDoc, "colors")
  var table = colorsNode.findChild("indexedColors")
  if table == nil:
    table = newSpandomElement(qualified(document.stylesDoc, "indexedColors"))
    appendElement(colorsNode, table)
  else:
    table.children.setLen(0)
    table.dirty = true
  for value in colors:
    let child = newSpandomElement(qualified(document.stylesDoc, "rgbColor"))
    child.setAttr("rgb", normalizeArgb(value))
    appendElement(table, child)
  document.stylesDirty = true

proc setThemeColors*(document: XlStylesDocument,
                     colors: openArray[tuple[name, rgb: string]]) =
  ## Replace selected theme color slots while preserving other theme XML.
  if document.themeDoc == nil:
    failStyles("package has no theme part")
  let scheme = document.themeDoc.root.findDescendant("clrScheme")
  if scheme == nil:
    failStyles("theme has no <clrScheme>")
  for item in colors:
    let value = normalizeArgb(item.rgb, theme = true)
    var slot: XlSpandomNode = nil
    for child in scheme.children:
      if child.localName == item.name:
        slot = child
        break
    if slot == nil:
      slot = newSpandomElement(prefixOf(scheme.name) & item.name)
      appendElement(scheme, slot)
    let direct = slot.findChild("srgbClr")
    let system = slot.findChild("sysClr")
    let colorNode = if direct != nil: direct else: system
    if colorNode == nil:
      let added = newSpandomElement(prefixOf(scheme.name) & "srgbClr")
      added.setAttr("val", value)
      appendElement(slot, added)
    elif direct != nil:
      direct.setAttr("val", value)
    else:
      # `sysClr/@lastClr` is the concrete color; keep `@val` as the system name.
      system.setAttr("lastClr", value)
    slot.dirty = true
  scheme.dirty = true
  document.themeDirty = true

proc serializeStyles*(document: XlStylesDocument): string =
  ## Serialize `xl/styles.xml` for use by another package writer.
  ## Unmodified subtrees keep their original bytes through the span-based DOM.
  document.stylesDoc.serialize()

proc themeXml*(document: XlStylesDocument): string =
  ## Serialize the workbook theme part, or return an empty string when absent.
  if document.themePath.len == 0:
    return ""
  if document.themeDirty:
    document.themeDoc.serialize()
  else:
    document.package.readPart(document.themePath)

proc saveStyles*(document: XlStylesDocument) =
  ## Write dirty style and theme parts back to the package and reload it.
  if document.stylesDirty:
    document.package.markDirty("xl/styles.xml", document.stylesDoc.serialize())
  if document.themeDirty and document.themePath.len > 0:
    document.package.markDirty(document.themePath, document.themeDoc.serialize())
  document.package.save(document.path)
  document.stylesDirty = false
  document.themeDirty = false

# Typed format records (Phase 5.1b). The serializers are shared with the
# streaming writer so both paths produce the same OOXML for a given Style.

proc readString(node: XlSpandomNode, name: string): Option[string] =
  if node == nil:
    return none(string)
  let raw = node.attrValue(name)
  if raw.len == 0: none(string) else: some(raw)

proc readInt(node: XlSpandomNode, name: string): Option[int] =
  if node == nil:
    return none(int)
  let raw = node.attrValue(name)
  if raw.len == 0:
    return none(int)
  try:
    result = some(parseInt(raw))
  except ValueError:
    result = none(int)

proc readFloat(node: XlSpandomNode, name: string): Option[float] =
  if node == nil:
    return none(float)
  let raw = node.attrValue(name)
  if raw.len == 0:
    return none(float)
  try:
    result = some(parseFloat(raw))
  except ValueError:
    result = none(float)

proc readBool(node: XlSpandomNode, name: string): Option[bool] =
  if node == nil:
    return none(bool)
  let raw = node.attrValue(name).strip().toLowerAscii()
  case raw
  of "1", "true": some(true)
  of "0", "false": some(false)
  else: none(bool)

proc childString(node: XlSpandomNode, childName, attrName: string): Option[string] =
  if node == nil:
    return none(string)
  readString(node.findChild(childName), attrName)

proc childInt(node: XlSpandomNode, childName, attrName: string): Option[int] =
  if node == nil:
    return none(int)
  readInt(node.findChild(childName), attrName)

proc childFloat(node: XlSpandomNode, childName, attrName: string): Option[float] =
  if node == nil:
    return none(float)
  readFloat(node.findChild(childName), attrName)

proc childPresence(node: XlSpandomNode, childName: string): Option[bool] =
  ## `<b/>`, `<b val="1"/>` and `<b val="0"/>` become true, true and false.
  if node == nil:
    return none(bool)
  let child = node.findChild(childName)
  if child == nil:
    return none(bool)
  let value = child.readBool("val")
  if value.isSome: value else: some(true)

proc typedColor(node: XlSpandomNode): Color =
  if node == nil:
    return Color()
  result = Color(auto: (node.readBool("auto").get(false)),
                 rgb: node.readString("rgb").get(""),
                 tint: node.readFloat("tint").get(0.0))
  let theme = node.readInt("theme")
  if theme.isSome: result.hasTheme = true; result.theme = theme.get
  let indexed = node.readInt("indexed")
  if indexed.isSome: result.hasIndexed = true; result.indexed = indexed.get

proc typedFont(node: XlSpandomNode): Font =
  if node == nil:
    return
  result.name = childString(node, "name", "val").get("")
  result.charset = childInt(node, "charset", "val").get(0)
  result.family = childInt(node, "family", "val").get(0)
  result.size = childFloat(node, "sz", "val").get(0.0)
  let bold = childPresence(node, "b")
  if bold.isSome: result.hasBold = true; result.bold = bold.get
  let italic = childPresence(node, "i")
  if italic.isSome: result.hasItalic = true; result.italic = italic.get
  let strike = childPresence(node, "strike")
  if strike.isSome: result.hasStrike = true; result.strike = strike.get
  result.vertAlign = parseVerticalAlign(childString(node, "vertAlign", "val").get(""))
  result.color = typedColor(node.findChild("color"))
  result.scheme = parseFontScheme(childString(node, "scheme", "val").get(""))
  let underline = node.findChild("u")
  if underline != nil:
    result.underline = parseUnderline(underline.readString("val").get(""), ulSingle)

proc typedFill(node: XlSpandomNode): Fill =
  if node == nil:
    return
  let patternNode = node.findChild("patternFill")
  if patternNode != nil:
    let patternKind = parsePatternKind(patternNode.readString("patternType").get("")).get(pkNone)
    let fg = typedColor(patternNode.findChild("fgColor"))
    let bg = typedColor(patternNode.findChild("bgColor"))
    if patternKind == pkNone and fg.isEmpty and bg.isEmpty:
      # `<patternFill patternType="none"/>` with no colors is the empty fill.
      return
    result.kind = fkPattern
    result.pattern.kind = patternKind
    result.pattern.fgColor = fg
    result.pattern.bgColor = bg
    return
  let gradientNode = node.findChild("gradientFill")
  if gradientNode != nil:
    result.kind = fkGradient
    result.gradient.kind = parseGradientKind(gradientNode.readString("type").get(""))
    result.gradient.degree = gradientNode.readFloat("degree").get(0.0)
    result.gradient.left = gradientNode.readFloat("left").get(0.0)
    result.gradient.right = gradientNode.readFloat("right").get(0.0)
    result.gradient.top = gradientNode.readFloat("top").get(0.0)
    result.gradient.bottom = gradientNode.readFloat("bottom").get(0.0)
    for child in gradientNode.children:
      if child.localName == "stop":
        result.gradient.stops.add typedColor(child.findChild("color"))

proc typedSide(node: XlSpandomNode): Side =
  if node == nil:
    return
  result.style = parseBorderStyle(node.readString("style").get(""))
  result.color = typedColor(node.findChild("color"))

proc typedBorder(node: XlSpandomNode): Border =
  if node == nil:
    return
  let outline = node.readBool("outline")
  if outline.isSome: result.hasOutline = true; result.outline = outline.get
  let up = node.readBool("diagonalUp")
  if up.isSome: result.hasDiagonalUp = true; result.diagonalUp = up.get
  let down = node.readBool("diagonalDown")
  if down.isSome: result.hasDiagonalDown = true; result.diagonalDown = down.get
  result.left = typedSide(node.findChild("left"))
  result.right = typedSide(node.findChild("right"))
  result.top = typedSide(node.findChild("top"))
  result.bottom = typedSide(node.findChild("bottom"))
  result.diagonal = typedSide(node.findChild("diagonal"))
  result.vertical = typedSide(node.findChild("vertical"))
  result.horizontal = typedSide(node.findChild("horizontal"))

proc typedAlignment(node: XlSpandomNode): Alignment =
  if node == nil:
    return
  let horizontal = parseHorizontalAlign(node.readString("horizontal").get(""))
  if horizontal.isSome: result.hasHorizontal = true; result.horizontal = horizontal.get
  let vertical = parseVerticalAlignCell(node.readString("vertical").get(""))
  if vertical.isSome: result.hasVertical = true; result.vertical = vertical.get
  let rotation = node.readInt("textRotation")
  if rotation.isSome:
    result.hasTextRotation = true
    result.textRotation = rotation.get
    if rotation.get == 255: result.verticalText = true
  let wrap = node.readBool("wrapText")
  if wrap.isSome: result.hasWrapText = true; result.wrapText = wrap.get
  let shrink = node.readBool("shrinkToFit")
  if shrink.isSome: result.hasShrinkToFit = true; result.shrinkToFit = shrink.get
  let indent = node.readInt("indent")
  if indent.isSome: result.hasIndent = true; result.indent = indent.get
  let relIndent = node.readInt("relativeIndent")
  if relIndent.isSome: result.hasRelativeIndent = true; result.relativeIndent = relIndent.get
  let justify = node.readBool("justifyLastLine")
  if justify.isSome: result.hasJustifyLastLine = true; result.justifyLastLine = justify.get
  let order = node.readInt("readingOrder")
  if order.isSome: result.hasReadingOrder = true; result.readingOrder = order.get

proc typedProtection(node: XlSpandomNode): Protection =
  if node == nil:
    return
  let locked = node.readBool("locked")
  if locked.isSome: result.hasLocked = true; result.locked = locked.get
  let hidden = node.readBool("hidden")
  if hidden.isSome: result.hasHidden = true; result.hidden = hidden.get

proc numFmts*(document: XlStylesDocument): seq[XlNumFmtInfo] =
  ## Custom number formats declared in `<numFmts>`.
  for node in elementChildren(document.stylesDoc.root.findChild("numFmts")):
    if node.localName == "numFmt":
      result.add XlNumFmtInfo(
        id: attrInt(node, "numFmtId", -1),
        code: node.attrValue("formatCode"))

proc fonts*(document: XlStylesDocument): seq[Font] =
  ## Font records, indexed by `fontId` in `cellXfs` and `dxfs`.
  for node in elementChildren(document.stylesDoc.root.findChild("fonts")):
    if node.localName == "font":
      result.add typedFont(node)

proc fills*(document: XlStylesDocument): seq[Fill] =
  ## Fill records, indexed by `fillId` in `cellXfs` and `dxfs`.
  for node in elementChildren(document.stylesDoc.root.findChild("fills")):
    if node.localName == "fill":
      result.add typedFill(node)

proc borders*(document: XlStylesDocument): seq[Border] =
  ## Border records, indexed by `borderId` in `cellXfs` and `dxfs`.
  for node in elementChildren(document.stylesDoc.root.findChild("borders")):
    if node.localName == "border":
      result.add typedBorder(node)

proc numFmtCode(document: XlStylesDocument, id: int): string =
  if id < 0:
    return ""
  let builtin = writerStyles.builtinNumFmtCode(id)
  if builtin.len > 0:
    return builtin
  for item in document.numFmts:
    if item.id == id:
      return item.code
  ""

proc cellStyle*(document: XlStylesDocument, index: int): Style =
  ## Resolve one `cellXfs` record to a typed `Style`.
  let nodes = elementChildren(document.xfTable("cellXfs"))
  if index < 0 or index >= nodes.len:
    failStyles("cellXf index out of range: " & $index)
  let xf = nodes[index]
  let code = document.numFmtCode(attrInt(xf, "numFmtId", 0))
  if code.len > 0:
    result.numFmt.code = code
  let fontId = attrInt(xf, "fontId", 0)
  let fontList = document.fonts()
  if fontId >= 0 and fontId < fontList.len:
    result.font = fontList[fontId]
  let fillId = attrInt(xf, "fillId", 0)
  let fillList = document.fills()
  if fillId >= 0 and fillId < fillList.len:
    result.fill = fillList[fillId]
  let borderId = attrInt(xf, "borderId", 0)
  let borderList = document.borders()
  if borderId >= 0 and borderId < borderList.len:
    result.border = borderList[borderId]
  result.alignment = typedAlignment(xf.findChild("alignment"))
  result.protection = typedProtection(xf.findChild("protection"))

proc dxfStyles*(document: XlStylesDocument): seq[Style] =
  ## Differential formats as typed `Style` records, indexed by dxf id.
  for node in elementChildren(document.stylesDoc.root.findChild("dxfs")):
    if node.localName != "dxf":
      continue
    var style: Style
    let fmt = node.findChild("numFmt")
    if fmt != nil:
      let idOpt = readInt(fmt, "numFmtId")
      if idOpt.isSome:
        let code = document.numFmtCode(idOpt.get)
        if code.len > 0:
          style.numFmt.code = code
    style.font = typedFont(node.findChild("font"))
    style.fill = typedFill(node.findChild("fill"))
    style.border = typedBorder(node.findChild("border"))
    style.alignment = typedAlignment(node.findChild("alignment"))
    style.protection = typedProtection(node.findChild("protection"))
    result.add style

proc detachedFragment(xml: string): XlSpandomNode =
  let parsed = parseSpandom(xml)
  parsed.root.detachSpandom()
  result = parsed.root

proc appendRecord(document: XlStylesDocument, tableName, recordName, xml: string) =
  let table = ensureContainer(document.stylesDoc, tableName)
  appendElement(table, detachedFragment(xml))
  updateCount(table, recordName)
  document.stylesDirty = true

proc replaceElement(document: XlStylesDocument, tableName, recordName: string,
                    index: int, xml: string) =
  let table = ensureContainer(document.stylesDoc, tableName)
  var seen = 0
  for i, child in table.children:
    if child.name.len > 0 and child.localName == recordName:
      if seen == index:
        table.children[i] = detachedFragment(xml)
        table.dirty = true
        document.stylesDirty = true
        return
      inc seen
  failStyles(recordName & " index out of range: " & $index)

proc styleNumFmtCode(style: Style): string {.inline.} =
  style.numFmt.code

proc internNumFmt*(document: XlStylesDocument, code: string): int =
  ## Return the id of `code`, appending a custom format only when needed.
  if code.len == 0:
    return 0
  for id in 0 ..< 164:
    if writerStyles.builtinNumFmtCode(id) == code:
      return id
  for item in document.numFmts:
    if item.code == code:
      return item.id
  var next = 164
  for item in document.numFmts:
    if item.id >= next:
      next = item.id + 1
  document.appendRecord("numFmts", "numFmt", writerStyles.serializeNumFmt(next, code))
  result = next

proc internFont*(document: XlStylesDocument, font: Font): int =
  ## Return the id of an equal font, adding a new `<font>` when needed.
  for index, existing in document.fonts():
    if existing == font:
      return index
  document.appendRecord("fonts", "font", writerStyles.serializeFont(font))
  result = document.fonts().len - 1

proc internFill*(document: XlStylesDocument, fill: Fill): int =
  ## Return the id of an equal fill, adding a new `<fill>` when needed.
  for index, existing in document.fills():
    if existing == fill:
      return index
  document.appendRecord("fills", "fill", writerStyles.serializeFill(fill))
  result = document.fills().len - 1

proc internBorder*(document: XlStylesDocument, border: Border): int =
  ## Return the id of an equal border, adding a new `<border>` when needed.
  for index, existing in document.borders():
    if existing == border:
      return index
  document.appendRecord("borders", "border", writerStyles.serializeBorder(border))
  result = document.borders().len - 1

proc xfXml(document: XlStylesDocument, style: Style, xfId: int): string =
  let numFmtId = document.internNumFmt(styleNumFmtCode(style))
  let fontId = document.internFont(style.font)
  let fillId = document.internFill(style.fill)
  let borderId = document.internBorder(style.border)
  result = "<xf numFmtId=\"" & $numFmtId & "\" fontId=\"" & $fontId &
    "\" fillId=\"" & $fillId & "\" borderId=\"" & $borderId &
    "\" xfId=\"" & $xfId & "\""
  if style.numFmt != default(NumFmt): result.add " applyNumberFormat=\"1\""
  if style.font != default(Font): result.add " applyFont=\"1\""
  if style.fill != default(Fill): result.add " applyFill=\"1\""
  if style.border != default(Border): result.add " applyBorder=\"1\""
  let hasAlignment = style.alignment != default(Alignment)
  let hasProtection = style.protection != default(Protection)
  if hasAlignment: result.add " applyAlignment=\"1\""
  if hasProtection: result.add " applyProtection=\"1\""
  if not hasAlignment and not hasProtection:
    result.add "/>"
    return
  result.add '>'
  if hasAlignment: result.add writerStyles.serializeAlignment(style.alignment)
  if hasProtection: result.add writerStyles.serializeProtection(style.protection)
  result.add "</xf>"

proc addCellXf*(document: XlStylesDocument, style: Style, xfId = 0): int =
  ## Append a cell format and return its stable `cellXfs` index.
  let table = ensureContainer(document.stylesDoc, "cellXfs")
  result = elementChildren(table).len
  document.appendRecord("cellXfs", "xf", document.xfXml(style, xfId))

proc registerStyle*(document: XlStylesDocument, style: Style, xfId = 0): int =
  ## Return the id of an equal `cellXfs` record, appending one only when needed.
  ##
  ## The comparison uses the typed `Style` and the `xfId` attribute, so
  ## existing ids stay stable when the same style is requested twice. An
  ## explicit built-in `"General"` code compares equal to an unset number
  ## format because both serialize as `numFmtId="0"`.
  var wanted = style
  if wanted.numFmt.code == "General":
    wanted.numFmt.code = ""
  for info in document.xfs():
    if info.xfId != xfId:
      continue
    var existing = document.cellStyle(info.index)
    if existing.numFmt.code == "General":
      existing.numFmt.code = ""
    if existing == wanted:
      return info.index
  document.addCellXf(style, xfId)

proc updateCellXf*(document: XlStylesDocument, index: int, style: Style,
                   xfId = 0) =
  ## Replace `cellXfs[index]` without changing its id.
  document.replaceElement("cellXfs", "xf", index, document.xfXml(style, xfId))

proc clearCellXf*(document: XlStylesDocument, index: int) =
  ## Reset `cellXfs[index]` to the default format, keeping its id stable.
  document.replaceElement("cellXfs", "xf", index,
    "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>")

proc dxfXml(document: XlStylesDocument, style: Style): string =
  result = "<dxf>"
  if style.numFmt.code.len > 0:
    result.add "<numFmt numFmtId=\"" &
      $document.internNumFmt(style.numFmt.code) & "\"/>"
  if style.font != default(Font): result.add writerStyles.serializeFont(style.font)
  if style.fill != default(Fill): result.add writerStyles.serializeFill(style.fill)
  if style.border != default(Border): result.add writerStyles.serializeBorder(style.border)
  if style.alignment != default(Alignment):
    result.add writerStyles.serializeAlignment(style.alignment)
  if style.protection != default(Protection):
    result.add writerStyles.serializeProtection(style.protection)
  result.add "</dxf>"

proc addDxfStyle*(document: XlStylesDocument, style: Style): int =
  ## Append a typed differential format and return its stable dxf id.
  let table = ensureContainer(document.stylesDoc, "dxfs")
  result = elementChildren(table).len
  document.appendRecord("dxfs", "dxf", document.dxfXml(style))

proc updateDxfStyle*(document: XlStylesDocument, index: int, style: Style) =
  ## Replace `dxfs[index]` without changing the id used by formatting rules.
  document.replaceElement("dxfs", "dxf", index, document.dxfXml(style))

proc clearDxf*(document: XlStylesDocument, index: int) =
  ## Reset `dxfs[index]` to an empty differential format, keeping its id.
  document.replaceElement("dxfs", "dxf", index, "<dxf/>")
