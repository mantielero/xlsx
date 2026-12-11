#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Shared rich-string support for the streaming reader and writer.
##
## Rich strings are sequences of runs: each run carries text and the font
## properties from its `<rPr>` element. The parser consumes tokenizer events,
## so it works both on a complete `<si>` fragment and on the worksheet stream
## of an `<is>` cell. Namespaces are compared by local name.

import std/[options, strutils]
import ./core/styles
import ./xmlio/tokenizer
import ./writer/styles as styleWriter
export styles

runnableExamples:
  import std/strutils
  import xlsx/core/styles
  var runs: RichTexts = @[(text: "bold", font: Font(hasBold: true, bold: true))]
  doAssert richTextValue(runs) == "bold"
  doAssert "<rPr><b/></rPr>" in serializeRichText(runs, "is")

type
  XlsxRichTextState* = object
    ## Tokenizer state while collecting `<r><rPr>...<t>` runs.
    inRun*: bool
    inProperties*: bool
    inText*: bool
    phoneticDepth*: int
    runText*: string
    runFont*: Font
    runs*: RichTexts
    hasRuns*: bool

proc newRichTextState*(): XlsxRichTextState =
  ## Create an empty rich-text collector.
  result = XlsxRichTextState()

proc sliceEquals(slice: XlsxSlice, value: string): bool =
  if slice.len != value.len:
    return false
  for i in 0 ..< value.len:
    if slice.data[i] != byte(value[i]):
      return false
  true

proc localIs(token: XlsxXmlToken, name: string): bool {.inline.} =
  sliceEquals(token.localName, name)

proc attrSlice(token: XlsxXmlToken, name: string): XlsxSlice =
  for attr in token.attrs:
    if sliceEquals(attr.localName, name):
      return attr.value
  result.data = nil
  result.len = 0

proc attrString(token: XlsxXmlToken, name: string): string =
  let slice = token.attrSlice(name)
  if slice.len == 0: "" else: slice.sliceString

proc attrBool(token: XlsxXmlToken, name: string, default: bool): bool =
  let value = token.attrString(name).strip().toLowerAscii
  case value
  of "": default
  of "1", "true": true
  of "0", "false": false
  else: default

proc attrInt(token: XlsxXmlToken, name: string): Option[int] =
  let value = token.attrString(name)
  if value.len == 0:
    return none(int)
  try:
    some(parseInt(value))
  except ValueError:
    none(int)

proc attrFloat(token: XlsxXmlToken, name: string): Option[float] =
  let value = token.attrString(name)
  if value.len == 0:
    return none(float)
  try:
    some(parseFloat(value))
  except ValueError:
    none(float)

proc applyFontColor(token: XlsxXmlToken, font: var Font) =
  if token.attrString("auto").len > 0: font.color.auto = token.attrBool("auto", false)
  let rgb = token.attrString("rgb")
  if rgb.len > 0: font.color.rgb = rgb
  let theme = token.attrInt("theme")
  if theme.isSome: font.color.hasTheme = true; font.color.theme = theme.get
  let indexed = token.attrInt("indexed")
  if indexed.isSome: font.color.hasIndexed = true; font.color.indexed = indexed.get
  let tint = token.attrFloat("tint")
  if tint.isSome: font.color.tint = tint.get

proc applyFontChild(token: XlsxXmlToken, font: var Font) =
  ## Read one child of `<rPr>` into `font`.
  if token.localIs("rFont") or token.localIs("name"):
    font.name = token.attrString("val")
  elif token.localIs("charset"):
    let v = token.attrInt("val"); if v.isSome: font.charset = v.get
  elif token.localIs("family"):
    let v = token.attrInt("val"); if v.isSome: font.family = v.get
  elif token.localIs("sz"):
    let v = token.attrFloat("val"); if v.isSome: font.size = v.get
  elif token.localIs("b"):
    font.hasBold = true; font.bold = token.attrBool("val", true)
  elif token.localIs("i"):
    font.hasItalic = true; font.italic = token.attrBool("val", true)
  elif token.localIs("strike"):
    font.hasStrike = true; font.strike = token.attrBool("val", true)
  elif token.localIs("u"):
    font.underline = parseUnderline(token.attrString("val"), ulSingle)
  elif token.localIs("vertAlign"):
    font.vertAlign = parseVerticalAlign(token.attrString("val"))
  elif token.localIs("color"):
    token.applyFontColor(font)
  elif token.localIs("scheme"):
    font.scheme = parseFontScheme(token.attrString("val"))

proc observeRichToken*(token: XlsxXmlToken, state: var XlsxRichTextState,
                       output: var string) =
  ## Consume one tokenizer event, appending decoded text to `output`.
  ##
  ## Text outside `<r>` stays in `output` only; text inside a run is also
  ## recorded in `state.runs`. Phonetic `<rPh>` content is always ignored.
  case token.kind
  of xtStart:
    if token.localIs("rPh"):
      inc state.phoneticDepth
      return
    if state.phoneticDepth > 0:
      return
    if token.localIs("r"):
      if not state.inRun:
        state.inRun = true
        state.hasRuns = true
        state.runText = ""
        state.runFont = default(Font)
      return
    if state.inRun and token.localIs("rPr"):
      state.inProperties = true
      return
    if state.inProperties:
      token.applyFontChild(state.runFont)
      return
    if token.localIs("t"):
      state.inText = true
  of xtEnd:
    if token.localIs("rPh"):
      if state.phoneticDepth > 0:
        dec state.phoneticDepth
      return
    if state.phoneticDepth > 0:
      return
    if token.localIs("rPr") and state.inProperties:
      state.inProperties = false
      return
    if token.localIs("t") and state.inText:
      state.inText = false
      return
    if token.localIs("r") and state.inRun:
      state.runs.add (text: state.runText, font: state.runFont)
      state.inRun = false
      state.runText = ""
      state.runFont = default(Font)
  of xtText, xtCData:
    if state.inText and state.phoneticDepth == 0:
      output.add token.text.sliceString
      if state.inRun:
        state.runText.add token.text.sliceString
  else:
    discard

proc collectRichText*(tokenizer: XlsxXmlTokenizer, state: var XlsxRichTextState,
                      output: var string) =
  ## Drain a tokenizer holding one `<si>` fragment into text and runs.
  while true:
    let token = tokenizer.next()
    case token.kind
    of xtEof, xtNeedMore: break
    else: token.observeRichToken(state, output)

proc richTextValue*(runs: RichTexts): string =
  ## Concatenate the text of all runs.
  for run in runs:
    result.add run.text

proc escapeRichText(value: string): string =
  result = newStringOfCap(value.len + 16)
  for c in value:
    case c
    of '&': result.add "&amp;"
    of '<': result.add "&lt;"
    of '>': result.add "&gt;"
    of '"': result.add "&quot;"
    of '\'': result.add "&apos;"
    else: result.add c

proc needsPreserve(value: string): bool {.inline.} =
  value.len > 0 and (value[0] == ' ' or value[^1] == ' ' or
    value.contains('\t') or value.contains('\n') or value.contains('\r'))

proc serializeRichText*(runs: RichTexts, tag: string): string =
  ## Serialize runs as `<tag>...</tag>`, where `tag` is `is` or `si`.
  result = "<" & tag & ">"
  for run in runs:
    result.add "<r>"
    if run.font != default(Font):
      result.add "<rPr>"
      result.add styleWriter.serializeFontProperties(run.font, forRun = true)
      result.add "</rPr>"
    result.add "<t"
    if needsPreserve(run.text):
      result.add " xml:space=\"preserve\""
    result.add '>'
    result.add escapeRichText(run.text)
    result.add "</t></r>"
  result.add "</" & tag & ">"
