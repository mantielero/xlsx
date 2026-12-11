#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Format registry for the constant-memory writer.
##
## The registry assigns stable ids to number formats, fonts, fills, borders and
## complete cell formats. Identical records share one id, so a writer can call
## `registerFormat` for every cell without growing the style tables. The
## resulting `xl/styles.xml` is produced by `serialize` and written to a ZIP
## part by `flush`, which is meant to be called when the writer closes.
##
## This first writer module creates styles from scratch: unknown children of an
## existing `styles.xml` (for example `dxfs` or `cellStyles`) are not yet
## carried over. The legacy save path keeps handling lossless editing.

import std/[options, strutils, tables]
import ../core/styles
import ../zipwriter

runnableExamples:
  import std/strutils
  import xlsx/core/styles
  var registry = newFormatRegistry()
  let bold = fontStyle(boldFont())
  let id = registry.registerFormat(bold)
  doAssert id == 1
  doAssert id == registry.registerFormat(bold)
  doAssert registry.serialize().contains("applyFont=\"1\"")

const
  XmlHeader* = "<?xml version=\"1.0\" encoding=\"UTF-8\" ?>\n"
    ## XML declaration used by the generated parts.
  StylesPart* = "xl/styles.xml"
    ## OPC part name of the workbook styles.
  MainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  FirstCustomNumFmt = 164
  # Built-in number-format codes indexed by numFmtId (ECMA-376 §18.8.30).
  # Entries 23-36 are reserved and map to "General". Stored as one
  # newline-separated spec and split at load to keep the source compact.
  BuiltinNumFmtSpec = "General\n0\n0.00\n#,##0\n#,##0.00\n($#,##0_);($#,##0)\n($#,##0_);[Red]($#,##0)\n($#,##0.00_);($#,##0.00)\n($#,##0.00_);[Red]($#,##0.00)\n0%\n0.00%\n0.00E+00\n# ?/?\n# ??/??\nm/d/yy\nd-mmm-yy\nd-mmm\nmmm-yy\nh:mm AM/PM\nh:mm:ss AM/PM\nh:mm\nh:mm:ss\nm/d/yy h:mm\nGeneral\nGeneral\nGeneral\nGeneral\nGeneral\nGeneral\nGeneral\nGeneral\nGeneral\nGeneral\nGeneral\nGeneral\nGeneral\nGeneral\n(#,##0_);(#,##0)\n(#,##0_);[Red](#,##0)\n(#,##0.00_);(#,##0.00)\n(#,##0.00_);[Red](#,##0.00)\n_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)\n_($* #,##0_);_($* (#,##0);_($* \"-\"_);_(@_)\n_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)\n_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)\nmm:ss\n[h]:mm:ss\nmm:ss.0\n##0.0E+0\n@"


type
  XlsxFormatRegistry* = ref object
    ## Deduplicating style table for a newly created workbook.
    numFmts: OrderedTable[string, int]
    fonts: OrderedTable[Font, int]
    fills: OrderedTable[Fill, int]
    borders: OrderedTable[Border, int]
    formats: OrderedTable[Style, int]
    fontCount: int
    fillCount: int
    borderCount: int
    xfCount: int
    nextCustomNumFmt: int

proc newFormatRegistry*(): XlsxFormatRegistry =
  ## Create a registry with the standard empty style records.
  ##
  ## Ids `0` (font), `0..1` (fills), `0` (border) and `0` (cell format) are the
  ## implicit defaults of a new workbook and are never returned by
  ## `registerFormat`.
  result = XlsxFormatRegistry(fontCount: 1, fillCount: 2, borderCount: 1,
                            xfCount: 1, nextCustomNumFmt: FirstCustomNumFmt)

proc formatCount*(registry: XlsxFormatRegistry): int {.inline.} =
  ## Number of `cellXfs` records, including the default record.
  registry.xfCount

proc numFmtCount*(registry: XlsxFormatRegistry): int {.inline.} =
  ## Number of custom number formats.
  registry.numFmts.len

proc fontCount*(registry: XlsxFormatRegistry): int {.inline.} =
  ## Number of font records, including the default record.
  registry.fontCount

proc fillCount*(registry: XlsxFormatRegistry): int {.inline.} =
  ## Number of fill records, including the two default records.
  registry.fillCount

proc borderCount*(registry: XlsxFormatRegistry): int {.inline.} =
  ## Number of border records, including the default record.
  registry.borderCount

let BuiltinNumFmtCodes = BuiltinNumFmtSpec.split('\n')
  ## Built-in number-format codes indexed by numFmtId.

proc builtinNumFmtCode*(id: int): string =
  ## Return the built-in number format for `id`, or an empty string.
  if id >= 0 and id < BuiltinNumFmtCodes.len: BuiltinNumFmtCodes[id] else: ""

proc addEscaped(result: var string, value: string, attribute: bool) =
  var special = false
  for c in value.items:
    case c
    of '&', '<', '>':
      special = true
      break
    of '"':
      if attribute:
        special = true
        break
    else:
      discard
  if not special:
    result.add(value)
    return
  for c in value.items:
    case c
    of '&': result.add("&amp;")
    of '<': result.add("&lt;")
    of '>': result.add("&gt;")
    of '"':
      if attribute: result.add("&quot;") else: result.add('"')
    else: result.add(c)

proc addAttr(result: var string, name, value: string) =
  result.add(' ')
  result.add(name)
  result.add("=\"")
  addEscaped(result, value, true)
  result.add('"')

proc addAttr(result: var string, name: string, value: int) =
  result.add(' ')
  result.add(name)
  result.add("=\"")
  result.add($value)
  result.add('"')

proc addAttr(result: var string, name: string, value: float) =
  result.add(' ')
  result.add(name)
  result.add("=\"")
  result.add($value)
  result.add('"')

proc addAttr(result: var string, name: string, value: bool) =
  result.add(' ')
  result.add(name)
  result.add("=\"")
  result.add(if value: "1" else: "0")
  result.add('"')

proc addColorAttrs(result: var string, color: Color) =
  if color.auto: addAttr(result, "auto", true)
  if color.rgb.len > 0: addAttr(result, "rgb", color.rgb)
  if color.hasIndexed: addAttr(result, "indexed", color.indexed)
  if color.hasTheme: addAttr(result, "theme", color.theme)
  if color.tint != 0.0: addAttr(result, "tint", color.tint)

proc addColor(result: var string, color: Color) =
  result.add("<color")
  addColorAttrs(result, color)
  result.add("/>")

proc addChildColor(result: var string, name: string, color: Color) =
  if color.isEmpty: return
  result.add('<')
  result.add(name)
  addColorAttrs(result, color)
  result.add("/>")

proc internNumFmt(registry: var XlsxFormatRegistry, fmt: NumFmt): int =
  if fmt.code.len == 0:
    return 0
  let code = fmt.code
  for id, builtin in BuiltinNumFmtCodes:
    if code == builtin:
      return id
  if registry.numFmts.hasKey(code):
    return registry.numFmts[code]
  result = registry.nextCustomNumFmt
  inc registry.nextCustomNumFmt
  registry.numFmts[code] = result

proc internFont(registry: var XlsxFormatRegistry, font: Font): int =
  if font.isEmpty:
    return 0
  if registry.fonts.hasKey(font):
    return registry.fonts[font]
  result = registry.fontCount
  inc registry.fontCount
  registry.fonts[font] = result

proc internFill(registry: var XlsxFormatRegistry, fill: Fill): int =
  if fill.isEmpty:
    return 0
  if registry.fills.hasKey(fill):
    return registry.fills[fill]
  result = registry.fillCount
  inc registry.fillCount
  registry.fills[fill] = result

proc internBorder(registry: var XlsxFormatRegistry, border: Border): int =
  if border.isEmpty:
    return 0
  if registry.borders.hasKey(border):
    return registry.borders[border]
  result = registry.borderCount
  inc registry.borderCount
  registry.borders[border] = result

proc numFmtIdOf(registry: XlsxFormatRegistry, fmt: NumFmt): int =
  if fmt.code.len == 0:
    return 0
  let code = fmt.code
  for id, builtin in BuiltinNumFmtCodes:
    if code == builtin:
      return id
  if registry.numFmts.hasKey(code): registry.numFmts[code] else: 0

proc fontIdOf(registry: XlsxFormatRegistry, font: Font): int =
  if font.isEmpty: 0 else: registry.fonts.getOrDefault(font, 0)

proc fillIdOf(registry: XlsxFormatRegistry, fill: Fill): int =
  if fill.isEmpty: 0 else: registry.fills.getOrDefault(fill, 0)

proc borderIdOf(registry: XlsxFormatRegistry, border: Border): int =
  if border.isEmpty: 0 else: registry.borders.getOrDefault(border, 0)

proc registerFormat*(registry: var XlsxFormatRegistry, style: Style): int =
  ## Register `style` and return its `cellXfs` index.
  if registry.formats.hasKey(style):
    return registry.formats[style]
  discard registry.internNumFmt(style.numFmt)
  discard registry.internFont(style.font)
  discard registry.internFill(style.fill)
  discard registry.internBorder(style.border)
  result = registry.xfCount
  inc registry.xfCount
  registry.formats[style] = result

proc addStrChild(result: var string, name, value: string) =
  if value.len == 0: return
  result.add('<'); result.add(name); addAttr(result, "val", value); result.add("/>")

proc addIntChild(result: var string, name: string, value: int) =
  result.add('<'); result.add(name); addAttr(result, "val", value); result.add("/>")

proc addFloatChild(result: var string, name: string, value: float) =
  result.add('<'); result.add(name); addAttr(result, "val", value); result.add("/>")

proc addFontProperties(result: var string, font: Font, forRun = false) =
  addStrChild(result, (if forRun: "rFont" else: "name"), font.name)
  if font.charset != 0: addIntChild(result, "charset", font.charset)
  if font.family != 0: addIntChild(result, "family", font.family)
  if font.size != 0.0: addFloatChild(result, "sz", font.size)
  if font.hasBold: result.add(if font.bold: "<b/>" else: "<b val=\"0\"/>")
  if font.hasItalic: result.add(if font.italic: "<i/>" else: "<i val=\"0\"/>")
  if font.hasStrike: result.add(if font.strike: "<strike/>" else: "<strike val=\"0\"/>")
  if font.vertAlign != vaBaseline: addStrChild(result, "vertAlign", font.vertAlign.toText)
  addChildColor(result, "color", font.color)
  if font.scheme != fsNone: addStrChild(result, "scheme", font.scheme.toText)
  if font.underline != ulNone:
    if font.underline == ulSingle:
      result.add("<u/>")
    else:
      result.add("<u"); addAttr(result, "val", font.underline.toText); result.add("/>")

proc addFont(result: var string, font: Font) =
  result.add("<font>"); result.addFontProperties(font); result.add("</font>")

proc addFill(result: var string, fill: Fill) =
  result.add("<fill>")
  if fill.kind == fkPattern:
    let pattern = fill.pattern
    result.add("<patternFill")
    addAttr(result, "patternType", pattern.kind.toText)
    if pattern.fgColor.isEmpty and pattern.bgColor.isEmpty:
      result.add("/>")
    else:
      result.add('>')
      addChildColor(result, "fgColor", pattern.fgColor)
      addChildColor(result, "bgColor", pattern.bgColor)
      result.add("</patternFill>")
  elif fill.kind == fkGradient:
    let gradient = fill.gradient
    result.add("<gradientFill")
    if gradient.kind != gkNone: addAttr(result, "type", gradient.kind.toText)
    if gradient.degree != 0.0: addAttr(result, "degree", gradient.degree)
    if gradient.left != 0.0: addAttr(result, "left", gradient.left)
    if gradient.right != 0.0: addAttr(result, "right", gradient.right)
    if gradient.top != 0.0: addAttr(result, "top", gradient.top)
    if gradient.bottom != 0.0: addAttr(result, "bottom", gradient.bottom)
    if gradient.stops.len == 0:
      result.add("/>")
    else:
      result.add('>')
      for i, color in gradient.stops:
        result.add("<stop"); addAttr(result, "position", i); result.add('>')
        addColor(result, color); result.add("</stop>")
      result.add("</gradientFill>")
  else:
    result.add("<patternFill patternType=\"none\"/>")
  result.add("</fill>")

proc addSide(result: var string, name: string, side: Side) =
  if side.isEmpty: return
  result.add('<'); result.add(name)
  if side.style != bsNone: addAttr(result, "style", side.style.toText)
  if side.color.isEmpty:
    result.add("/>")
  else:
    result.add('>'); addChildColor(result, "color", side.color)
    result.add("</"); result.add(name); result.add('>')

proc addBorder(result: var string, border: Border) =
  result.add("<border")
  if border.hasOutline: addAttr(result, "outline", border.outline)
  if border.hasDiagonalUp: addAttr(result, "diagonalUp", border.diagonalUp)
  if border.hasDiagonalDown: addAttr(result, "diagonalDown", border.diagonalDown)
  if border.left.isEmpty and border.right.isEmpty and border.top.isEmpty and
     border.bottom.isEmpty and border.diagonal.isEmpty and
     border.vertical.isEmpty and border.horizontal.isEmpty:
    result.add("/>"); return
  result.add('>')
  addSide(result, "left", border.left)
  addSide(result, "right", border.right)
  addSide(result, "top", border.top)
  addSide(result, "bottom", border.bottom)
  addSide(result, "diagonal", border.diagonal)
  addSide(result, "vertical", border.vertical)
  addSide(result, "horizontal", border.horizontal)
  result.add("</border>")

proc addAlignment(result: var string, alignment: Alignment) =
  result.add("<alignment")
  if alignment.hasHorizontal: addAttr(result, "horizontal", alignment.horizontal.toText)
  if alignment.hasVertical: addAttr(result, "vertical", alignment.vertical.toText)
  if alignment.hasWrapText: addAttr(result, "wrapText", alignment.wrapText)
  if alignment.hasShrinkToFit: addAttr(result, "shrinkToFit", alignment.shrinkToFit)
  if alignment.hasIndent: addAttr(result, "indent", alignment.indent)
  if alignment.hasRelativeIndent: addAttr(result, "relativeIndent", alignment.relativeIndent)
  if alignment.hasJustifyLastLine: addAttr(result, "justifyLastLine", alignment.justifyLastLine)
  if alignment.hasReadingOrder: addAttr(result, "readingOrder", alignment.readingOrder)
  if alignment.verticalText:
    addAttr(result, "textRotation", 255)
  elif alignment.hasTextRotation:
    let rotation = alignment.textRotation
    addAttr(result, "textRotation", (if rotation < 0: abs(rotation) + 90 else: rotation))
  result.add("/>")

proc addProtection(result: var string, protection: Protection) =
  result.add("<protection")
  if protection.hasLocked: addAttr(result, "locked", protection.locked)
  if protection.hasHidden: addAttr(result, "hidden", protection.hidden)
  result.add("/>")

proc addXf(registry: XlsxFormatRegistry, result: var string, style: Style) =
  result.add("<xf")
  addAttr(result, "numFmtId", registry.numFmtIdOf(style.numFmt))
  addAttr(result, "fontId", registry.fontIdOf(style.font))
  addAttr(result, "fillId", registry.fillIdOf(style.fill))
  addAttr(result, "borderId", registry.borderIdOf(style.border))
  addAttr(result, "xfId", 0)
  if style.numFmt.code.len > 0: addAttr(result, "applyNumberFormat", true)
  if not style.font.isEmpty: addAttr(result, "applyFont", true)
  if not style.fill.isEmpty: addAttr(result, "applyFill", true)
  if not style.border.isEmpty: addAttr(result, "applyBorder", true)
  let hasAlignment = not style.alignment.isEmpty
  let hasProtection = not style.protection.isEmpty
  if hasAlignment: addAttr(result, "applyAlignment", true)
  if hasProtection: addAttr(result, "applyProtection", true)
  if not hasAlignment and not hasProtection:
    result.add("/>"); return
  result.add('>')
  if hasAlignment: addAlignment(result, style.alignment)
  if hasProtection: addProtection(result, style.protection)
  result.add("</xf>")

proc serialize*(registry: XlsxFormatRegistry): string =
  ## Build the complete `xl/styles.xml` part.
  ##
  ## Records are emitted in insertion order, which is also the order of the
  ## ids returned by `registerFormat`.
  result = newStringOfCap(256 + registry.formats.len * 160 +
                          registry.fonts.len * 96 + registry.fills.len * 96 +
                          registry.borders.len * 96 + registry.numFmts.len * 80)
  result.add(XmlHeader)
  result.add("<styleSheet xmlns=\"")
  result.add(MainNamespace)
  result.add("\">")

  if registry.numFmts.len > 0:
    result.add("<numFmts")
    addAttr(result, "count", registry.numFmts.len)
    result.add('>')
    for code, id in registry.numFmts:
      result.add("<numFmt")
      addAttr(result, "numFmtId", id)
      addAttr(result, "formatCode", code)
      result.add("/>")
    result.add("</numFmts>")

  result.add("<fonts")
  addAttr(result, "count", registry.fontCount)
  result.add("><font/>")
  for font in registry.fonts.keys:
    addFont(result, font)
  result.add("</fonts>")

  result.add("<fills")
  addAttr(result, "count", registry.fillCount)
  result.add("><fill><patternFill patternType=\"none\"/></fill>" &
             "<fill><patternFill patternType=\"none\"/></fill>")
  for fill in registry.fills.keys:
    addFill(result, fill)
  result.add("</fills>")

  result.add("<borders")
  addAttr(result, "count", registry.borderCount)
  result.add("><border/>")
  for border in registry.borders.keys:
    addBorder(result, border)
  result.add("</borders>")

  result.add("<cellXfs")
  addAttr(result, "count", registry.xfCount)
  result.add("><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>")
  for style in registry.formats.keys:
    addXf(registry, result, style)
  result.add("</cellXfs></styleSheet>")

proc serializeFont*(font: Font): string =
  ## Serialize one `<font>` record for use by style editors.
  addFont(result, font)

proc serializeFontProperties*(font: Font, forRun = false): string =
  ## Serialize the child elements of a `<font>` or `<rPr>` record.
  ## `forRun` selects the `rFont` element used by rich-string runs.
  result.addFontProperties(font, forRun)

proc serializeFill*(fill: Fill): string =
  ## Serialize one `<fill>` record for use by style editors.
  addFill(result, fill)

proc serializeBorder*(border: Border): string =
  ## Serialize one `<border>` record for use by style editors.
  addBorder(result, border)

proc serializeAlignment*(alignment: Alignment): string =
  ## Serialize one `<alignment>` record for use by style editors.
  addAlignment(result, alignment)

proc serializeProtection*(protection: Protection): string =
  ## Serialize one `<protection>` record for use by style editors.
  addProtection(result, protection)

proc serializeNumFmt*(id: int, code: string): string =
  ## Serialize one `<numFmt>` record for use by style editors.
  result = "<numFmt"
  addAttr(result, "numFmtId", id)
  addAttr(result, "formatCode", code)
  result.add "/>"

proc flush*(registry: XlsxFormatRegistry, writer: XlsxZipWriter) =
  ## Write `xl/styles.xml` to `writer`; call this before closing the archive.
  writer.addEntry(StylesPart, registry.serialize())

# ----------------------------------------------------------------------------
# Appending to an existing styles.xml
# ----------------------------------------------------------------------------

proc seedCounts*(registry: XlsxFormatRegistry, fontCount, fillCount,
                 borderCount, xfCount, nextCustomNumFmt: int) =
  ## Seed the registry so newly registered records get ids after the ones that
  ## already exist in an opened file's `styles.xml`.
  registry.fontCount = max(1, fontCount)
  registry.fillCount = max(2, fillCount)
  registry.borderCount = max(1, borderCount)
  registry.xfCount = max(1, xfCount)
  registry.nextCustomNumFmt = max(FirstCustomNumFmt, nextCustomNumFmt)

proc appendedNumFmts*(registry: XlsxFormatRegistry): string =
  ## `<numFmt>` fragments for the custom number formats registered here.
  for code, id in registry.numFmts:
    result.add serializeNumFmt(id, code)

proc appendedFonts*(registry: XlsxFormatRegistry): string =
  ## `<font>` fragments for the fonts registered here.
  for font in registry.fonts.keys:
    addFont(result, font)

proc appendedFills*(registry: XlsxFormatRegistry): string =
  ## `<fill>` fragments for the fills registered here.
  for fill in registry.fills.keys:
    addFill(result, fill)

proc appendedBorders*(registry: XlsxFormatRegistry): string =
  ## `<border>` fragments for the borders registered here.
  for border in registry.borders.keys:
    addBorder(result, border)

proc appendedXfs*(registry: XlsxFormatRegistry): string =
  ## `<xf>` fragments for the `cellXfs` records registered here.
  for style in registry.formats.keys:
    addXf(registry, result, style)

proc addedFontCount*(registry: XlsxFormatRegistry): int {.inline.} = registry.fonts.len
proc addedFillCount*(registry: XlsxFormatRegistry): int {.inline.} = registry.fills.len
proc addedBorderCount*(registry: XlsxFormatRegistry): int {.inline.} = registry.borders.len
proc addedXfCount*(registry: XlsxFormatRegistry): int {.inline.} = registry.formats.len
proc addedNumFmtCount*(registry: XlsxFormatRegistry): int {.inline.} = registry.numFmts.len
