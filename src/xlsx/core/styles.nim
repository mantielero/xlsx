##
## Style model (ECMA-376 §18.8, `styles.xml`).
##
## The model has two layers:
##
## - concrete *value* types (`Font`, `Fill`, `Border`, `Alignment`, ...) whose
##   fields carry explicit defaults. These describe a resolved style.
## - `*Patch` types (fields are `Option`) used where a style is applied only in
##   part: differential formats and the editor's `+` combinator. A patch records
##   which fields were set, which the writer needs to reproduce attributes such
##   as `<b val="0"/>` versus an absent element.
##
## Each OOXML string attribute has an enum counterpart with `toText`/`fromText`
## conversions so the reader and writer never compare raw strings.

import std/options
export options

# ----------------------------------------------------------------------------
# Attribute enumerations
# ----------------------------------------------------------------------------

type
  Underline* = enum
    ## `<u val>` values.
    ulNone, ulSingle, ulDouble, ulSingleAccounting, ulDoubleAccounting

  VerticalAlign* = enum
    ## `<vertAlign val>` values.
    vaBaseline, vaSuperscript, vaSubscript

  FontScheme* = enum
    ## `<scheme val>` values.
    fsNone, fsMajor, fsMinor

  HorizontalAlign* = enum
    ## `<alignment horizontal>` values.
    haGeneral, haLeft, haCenter, haRight, haFill, haJustify,
    haCenterContinuous, haDistributed

  VerticalAlignCell* = enum
    ## `<alignment vertical>` values.
    vcTop, vcCenter, vcBottom, vcJustify, vcDistributed

  PatternKind* = enum
    ## `<patternFill patternType>` values.
    pkNone, pkSolid, pkMediumGray, pkDarkGray, pkLightGray, pkDarkHorizontal,
    pkDarkVertical, pkDarkDown, pkDarkUp, pkDarkGrid, pkDarkTrellis,
    pkLightHorizontal, pkLightVertical, pkLightDown, pkLightUp, pkLightGrid,
    pkLightTrellis, pkGray125, pkGray0625

  BorderStyle* = enum
    ## Border side style (`<left style>`, ...).
    bsNone, bsThin, bsMedium, bsDashed, bsDotted, bsThick, bsDouble, bsHair,
    bsMediumDashed, bsDashDot, bsMediumDashDot, bsDashDotDot,
    bsMediumDashDotDot, bsSlantDashDot

  GradientKind* = enum
    ## `<gradientFill type>` values.
    gkNone, gkLinear, gkPath

  FillKind* = enum
    ## Which fill representation a `<fill>` uses.
    fkNone, fkPattern, fkGradient

# ----------------------------------------------------------------------------
# Enum <-> OOXML text
# ----------------------------------------------------------------------------

func toText*(u: Underline): string =
  case u
  of ulNone: ""
  of ulSingle: "single"
  of ulDouble: "double"
  of ulSingleAccounting: "singleAccounting"
  of ulDoubleAccounting: "doubleAccounting"

func parseUnderline*(s: string, default = ulNone): Underline =
  ## `<u/>` with no value means `single`; absent is handled by the caller.
  if s.len == 0: return default
  case s
  of "none": ulNone
  of "double": ulDouble
  of "singleAccounting": ulSingleAccounting
  of "doubleAccounting": ulDoubleAccounting
  else: ulSingle

func toText*(v: VerticalAlign): string =
  case v
  of vaBaseline: "baseline"
  of vaSuperscript: "superscript"
  of vaSubscript: "subscript"

func parseVerticalAlign*(s: string, default = vaBaseline): VerticalAlign =
  case s
  of "superscript": vaSuperscript
  of "subscript": vaSubscript
  of "baseline": vaBaseline
  else: default

func toText*(s: FontScheme): string =
  case s
  of fsNone: ""
  of fsMajor: "major"
  of fsMinor: "minor"

func parseFontScheme*(s: string): FontScheme =
  case s
  of "major": fsMajor
  of "minor": fsMinor
  else: fsNone

func toText*(h: HorizontalAlign): string =
  case h
  of haGeneral: "general"
  of haLeft: "left"
  of haCenter: "center"
  of haRight: "right"
  of haFill: "fill"
  of haJustify: "justify"
  of haCenterContinuous: "centerContinuous"
  of haDistributed: "distributed"

func parseHorizontalAlign*(s: string): Option[HorizontalAlign] =
  case s
  of "general": some(haGeneral)
  of "left": some(haLeft)
  of "center": some(haCenter)
  of "right": some(haRight)
  of "fill": some(haFill)
  of "justify": some(haJustify)
  of "centerContinuous": some(haCenterContinuous)
  of "distributed": some(haDistributed)
  else: none(HorizontalAlign)

func toText*(v: VerticalAlignCell): string =
  case v
  of vcTop: "top"
  of vcCenter: "center"
  of vcBottom: "bottom"
  of vcJustify: "justify"
  of vcDistributed: "distributed"

func parseVerticalAlignCell*(s: string): Option[VerticalAlignCell] =
  case s
  of "top": some(vcTop)
  of "center": some(vcCenter)
  of "bottom": some(vcBottom)
  of "justify": some(vcJustify)
  of "distributed": some(vcDistributed)
  else: none(VerticalAlignCell)

func toText*(p: PatternKind): string =
  case p
  of pkNone: "none"
  of pkSolid: "solid"
  of pkMediumGray: "mediumGray"
  of pkDarkGray: "darkGray"
  of pkLightGray: "lightGray"
  of pkDarkHorizontal: "darkHorizontal"
  of pkDarkVertical: "darkVertical"
  of pkDarkDown: "darkDown"
  of pkDarkUp: "darkUp"
  of pkDarkGrid: "darkGrid"
  of pkDarkTrellis: "darkTrellis"
  of pkLightHorizontal: "lightHorizontal"
  of pkLightVertical: "lightVertical"
  of pkLightDown: "lightDown"
  of pkLightUp: "lightUp"
  of pkLightGrid: "lightGrid"
  of pkLightTrellis: "lightTrellis"
  of pkGray125: "gray125"
  of pkGray0625: "gray0625"

func parsePatternKind*(s: string): Option[PatternKind] =
  for p in PatternKind:
    if toText(p) == s: return some(p)
  none(PatternKind)

func toText*(b: BorderStyle): string =
  case b
  of bsNone: ""
  of bsThin: "thin"
  of bsMedium: "medium"
  of bsDashed: "dashed"
  of bsDotted: "dotted"
  of bsThick: "thick"
  of bsDouble: "double"
  of bsHair: "hair"
  of bsMediumDashed: "mediumDashed"
  of bsDashDot: "dashDot"
  of bsMediumDashDot: "mediumDashDot"
  of bsDashDotDot: "dashDotDot"
  of bsMediumDashDotDot: "mediumDashDotDot"
  of bsSlantDashDot: "slantDashDot"

func parseBorderStyle*(s: string): BorderStyle =
  case s
  of "thin": bsThin
  of "medium": bsMedium
  of "dashed": bsDashed
  of "dotted": bsDotted
  of "thick": bsThick
  of "double": bsDouble
  of "hair": bsHair
  of "mediumDashed": bsMediumDashed
  of "dashDot": bsDashDot
  of "mediumDashDot": bsMediumDashDot
  of "dashDotDot": bsDashDotDot
  of "mediumDashDotDot": bsMediumDashDotDot
  of "slantDashDot": bsSlantDashDot
  else: bsNone

func toText*(g: GradientKind): string =
  case g
  of gkNone: ""
  of gkLinear: "linear"
  of gkPath: "path"

func parseGradientKind*(s: string): GradientKind =
  case s
  of "linear": gkLinear
  of "path": gkPath
  else: gkNone

# ----------------------------------------------------------------------------
# Color
# ----------------------------------------------------------------------------

type
  Color* = object
    ## A spreadsheet color. `isEmpty` is true when no channel is set, which the
    ## writer treats as "no color element".
    auto*: bool
    rgb*: string
      ## 6 or 8 hex digits (ARGB).
    hasTheme*: bool
    theme*: int
      ## Theme index (valid only when `hasTheme`).
    hasIndexed*: bool
    indexed*: int
      ## Indexed palette entry (valid only when `hasIndexed`).
    tint*: float
      ## Tint in -1..1.

  ColorPatch* = object
    ## Partial color, used in differential formats.
    auto*: Option[bool]
    rgb*: Option[string]
    theme*: Option[int]
    indexed*: Option[int]
    tint*: Option[float]

func initColor*(rgb = ""): Color =
  Color(rgb: rgb)

func isEmpty*(c: Color): bool =
  not c.auto and c.rgb.len == 0 and not c.hasTheme and not c.hasIndexed and
    c.tint == 0.0

func isEmpty*(c: ColorPatch): bool =
  c.auto.isNone and c.rgb.isNone and c.theme.isNone and c.indexed.isNone and
    c.tint.isNone

func toPatch*(c: Color): ColorPatch =
  if c.isEmpty: return ColorPatch()
  if c.auto: result.auto = some(true)
  if c.rgb.len > 0: result.rgb = some(c.rgb)
  if c.hasTheme: result.theme = some(c.theme)
  if c.hasIndexed: result.indexed = some(c.indexed)
  if c.tint != 0.0: result.tint = some(c.tint)

# ----------------------------------------------------------------------------
# Font
# ----------------------------------------------------------------------------

type
  Font* = object
    ## A resolved font. Unset string fields are ""; `has*` flags record whether
    ## an optional toggle (bold/italic/strike) was set and to what value.
    name*: string
    charset*: int
      ## 0 means unset.
    family*: int
      ## 0 means unset.
    size*: float
      ## 0 means unset.
    hasBold*: bool
    bold*: bool
    hasItalic*: bool
    italic*: bool
    hasStrike*: bool
    strike*: bool
    underline*: Underline
    vertAlign*: VerticalAlign
    color*: Color
    scheme*: FontScheme

  FontPatch* = object
    ## Partial font, used by `StylePatch` and rich-text runs. Each field is
    ## `some` only when the caller wants to override the corresponding attribute.
    name*: Option[string]            ## `rFont` / `name` value.
    charset*: Option[int]            ## `charset` value.
    family*: Option[int]             ## `family` value.
    size*: Option[float]             ## `sz` value in points.
    bold*: Option[bool]              ## `<b/>` on/off.
    italic*: Option[bool]            ## `<i/>` on/off.
    strike*: Option[bool]            ## `<strike/>` on/off.
    underline*: Option[Underline]    ## `<u/>` underline kind.
    vertAlign*: Option[VerticalAlign] ## `<vertAlign/>` baseline/super/sub.
    color*: Option[ColorPatch]       ## `<color/>` for the run.
    scheme*: Option[FontScheme]      ## `<scheme/>` major/minor.

func toPatch*(f: Font): FontPatch =
  if f.name.len > 0: result.name = some(f.name)
  if f.charset != 0: result.charset = some(f.charset)
  if f.family != 0: result.family = some(f.family)
  if f.size != 0: result.size = some(f.size)
  if f.hasBold: result.bold = some(f.bold)
  if f.hasItalic: result.italic = some(f.italic)
  if f.hasStrike: result.strike = some(f.strike)
  if f.underline != ulNone: result.underline = some(f.underline)
  if f.vertAlign != vaBaseline: result.vertAlign = some(f.vertAlign)
  if not f.color.isEmpty: result.color = some(f.color.toPatch)
  if f.scheme != fsNone: result.scheme = some(f.scheme)

func applyPatch*(f: var Font, p: FontPatch) =
  if p.name.isSome: f.name = p.name.get
  if p.charset.isSome: f.charset = p.charset.get
  if p.family.isSome: f.family = p.family.get
  if p.size.isSome: f.size = p.size.get
  if p.bold.isSome: f.hasBold = true; f.bold = p.bold.get
  if p.italic.isSome: f.hasItalic = true; f.italic = p.italic.get
  if p.strike.isSome: f.hasStrike = true; f.strike = p.strike.get
  if p.underline.isSome: f.underline = p.underline.get
  if p.vertAlign.isSome: f.vertAlign = p.vertAlign.get
  if p.color.isSome:
    let c = p.color.get
    if c.auto.isSome: f.color.auto = c.auto.get
    if c.rgb.isSome: f.color.rgb = c.rgb.get
    if c.theme.isSome: f.color.hasTheme = true; f.color.theme = c.theme.get
    if c.indexed.isSome: f.color.hasIndexed = true; f.color.indexed = c.indexed.get
    if c.tint.isSome: f.color.tint = c.tint.get
  if p.scheme.isSome: f.scheme = p.scheme.get

func isEmpty*(f: Font): bool =
  f == Font()

# ----------------------------------------------------------------------------
# Pattern / gradient / fill
# ----------------------------------------------------------------------------

type
  Pattern* = object
    kind*: PatternKind
    fgColor*: Color
    bgColor*: Color

  Gradient* = object
    kind*: GradientKind
    degree*: float
      ## 0 means unset.
    left*, right*, top*, bottom*: float
      ## Each 0 means unset (gradient fill offsets are 0..1; 0 is the default).
    stops*: seq[Color]

  Fill* = object
    kind*: FillKind
    pattern*: Pattern
    gradient*: Gradient

func isEmpty*(f: Fill): bool = f.kind == fkNone

func solidFill*(rgb: string): Fill =
  Fill(kind: fkPattern, pattern: Pattern(kind: pkSolid, fgColor: initColor(rgb)))

# ----------------------------------------------------------------------------
# Border
# ----------------------------------------------------------------------------

type
  Side* = object
    style*: BorderStyle
    color*: Color

  Border* = object
    ## Border flags use explicit bools; `has*` records presence for the
    ## `outline`/`diagonalUp`/`diagonalDown` attributes.
    hasOutline*: bool
    outline*: bool
    hasDiagonalUp*: bool
    diagonalUp*: bool
    hasDiagonalDown*: bool
    diagonalDown*: bool
    left*, right*, top*, bottom*, diagonal*, vertical*, horizontal*: Side

func isEmpty*(s: Side): bool = s.style == bsNone and s.color.isEmpty

func isEmpty*(b: Border): bool =
  b.left.isEmpty and b.right.isEmpty and b.top.isEmpty and b.bottom.isEmpty and
    b.diagonal.isEmpty and b.vertical.isEmpty and b.horizontal.isEmpty and
    not b.hasOutline and not b.hasDiagonalUp and not b.hasDiagonalDown

# ----------------------------------------------------------------------------
# Alignment and cell protection
# ----------------------------------------------------------------------------

type
  Alignment* = object
    hasHorizontal*: bool
    horizontal*: HorizontalAlign
    hasVertical*: bool
    vertical*: VerticalAlignCell
    hasTextRotation*: bool
    textRotation*: int
      ## -90..180, or 255 for vertical text.
    hasWrapText*: bool
    wrapText*: bool
    hasShrinkToFit*: bool
    shrinkToFit*: bool
    hasIndent*: bool
    indent*: int
    hasRelativeIndent*: bool
    relativeIndent*: int
    hasJustifyLastLine*: bool
    justifyLastLine*: bool
    hasReadingOrder*: bool
    readingOrder*: int
    verticalText*: bool
      ## Mirrors `textRotation == 255`; kept for round-trip clarity.

  Protection* = object
    hasLocked*: bool
    locked*: bool
    hasHidden*: bool
    hidden*: bool

func isEmpty*(a: Alignment): bool =
  a == Alignment()

func isEmpty*(p: Protection): bool = p == Protection()

# ----------------------------------------------------------------------------
# Composite style
# ----------------------------------------------------------------------------

type
  NumFmt* = object
    ## A number format code (`""` means General / unset).
    code*: string

  Style* = object
    ## A resolved cell style.
    numFmt*: NumFmt
    font*: Font
    fill*: Fill
    border*: Border
    alignment*: Alignment
    protection*: Protection

  StylePatch* = object
    ## A partial style used by the editor's `+` and by differential formats.
    numFmt*: Option[string]
    font*: FontPatch
    fill*: Option[Fill]
    border*: Option[Border]
    alignment*: Option[Alignment]
    protection*: Option[Protection]

func isEmpty*(s: Style): bool =
  s == Style()

func toPatch*(s: Style): StylePatch =
  if s.numFmt.code.len > 0: result.numFmt = some(s.numFmt.code)
  result.font = s.font.toPatch
  if not s.fill.isEmpty: result.fill = some(s.fill)
  if not s.border.isEmpty: result.border = some(s.border)
  if not s.alignment.isEmpty: result.alignment = some(s.alignment)
  if not s.protection.isEmpty: result.protection = some(s.protection)

func applyPatch*(s: var Style, p: StylePatch) =
  if p.numFmt.isSome: s.numFmt.code = p.numFmt.get
  s.font.applyPatch(p.font)
  if p.fill.isSome: s.fill = p.fill.get
  if p.border.isSome: s.border = p.border.get
  if p.alignment.isSome: s.alignment = p.alignment.get
  if p.protection.isSome: s.protection = p.protection.get

func `+`*(a, b: StylePatch): StylePatch =
  ## Combine two patches, `b` overriding `a` field by field.
  result = a
  template over(dst: untyped, src: untyped) =
    if src.isSome: dst = src
  over(result.numFmt, b.numFmt)
  over(result.font.name, b.font.name)
  over(result.font.charset, b.font.charset)
  over(result.font.family, b.font.family)
  over(result.font.size, b.font.size)
  over(result.font.bold, b.font.bold)
  over(result.font.italic, b.font.italic)
  over(result.font.strike, b.font.strike)
  over(result.font.underline, b.font.underline)
  over(result.font.vertAlign, b.font.vertAlign)
  over(result.font.color, b.font.color)
  over(result.font.scheme, b.font.scheme)
  over(result.fill, b.fill)
  over(result.border, b.border)
  over(result.alignment, b.alignment)
  over(result.protection, b.protection)

# ----------------------------------------------------------------------------
# Rich text runs
# ----------------------------------------------------------------------------

type
  RichText* = tuple
    ## One rich-text run: its text and the font of the run.
    text: string
    font: Font

  RichTexts* = seq[RichText]
    ## A sequence of rich-text runs.

# ----------------------------------------------------------------------------
# Small builders (keep call sites concise)
# ----------------------------------------------------------------------------

func boldFont*(): Font =
  ## A font that is explicitly bold.
  Font(hasBold: true, bold: true)

func italicFont*(): Font =
  Font(hasItalic: true, italic: true)

func numFmtStyle*(code: string): Style =
  ## A style with only a number-format code.
  Style(numFmt: NumFmt(code: code))

func fontStyle*(font: Font): Style =
  Style(font: font)
