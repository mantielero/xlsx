#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Font-free column and row autofit.
##
## Column widths are derived from embedded glyph-advance tables for Calibri 11
## (the Excel default) and Arial 11, so no font file or platform API is needed.
## The pixel width of each cell text is converted to Excel character units with
## the ECMA-376 formula: `Truncate((pixels + padding) / maxDigitWidth * 256) /
## 256`. CJK code points use twice the font's default advance width, and
## explicit line breaks increase the fitted row height.
##
## runnableExamples:
##   doAssert textPixelWidth("0000") == 28
##   doAssert textLineCount("first\nsecond") == 2
##   let options = XlsxAutofitOptions(minWidth: 0.0)
##   doAssert columnWidthFromPixels(56, options) == 8.7109375

import std/math
import ../writer/numbers
import ../writer/stream as writestream

type
  XlsxAutofitFont* = enum
    ## Bundled font metrics used for width estimation.
    afCalibri11
      ## Calibri 11 pt, the default Excel font (7 px maximum digit width).
    afArial11
      ## Arial 11 pt (8 px maximum digit width).

  XlsxAutofitOptions* = object
    ## Tunable parameters for autofit.
    enabled*: bool = false
      ## Whether `writeSheet` applies the computed sizes.
    font*: XlsxAutofitFont = afCalibri11
      ## Embedded metrics table to use.
    padding*: int = 5
      ## Cell padding in pixels required by ECMA-376.
    minWidth*: float = 8.43
      ## Smallest emitted column width; Excel's default is 8.43 characters.
    maxWidth*: float = 255.0
      ## Largest emitted column width; Excel's limit is 255 characters.
    rowHeight*: float = 15.0
      ## Height of one text line in points.

  XlsxAutofitError* = object of CatchableError
    ## Raised when autofit options or computed dimensions are out of range.

const
  # One character per printable ASCII code point (32..126). Each character
  # stores `advanceWidth + 48`, keeping every entry a single Nim string byte.
  Calibri11Widths =
    "44577;73557734377777777777337777<888977994687;997988798;887565775787874883373;888856587:7766368"
  Arial11Widths =
    "54688=:3557835338888888888338887>:99:88::4698<::8:998:9=998444785887884883383=888857587;7776368"
  MaxRowHeight = 409.5
    ## Excel's maximum row height in points.

proc defaultAutofitOptions*(): XlsxAutofitOptions {.inline.} =
  ## Return Calibri 11 metrics with Excel's default padding and sizes.
  XlsxAutofitOptions()

proc failAutofit(message: string) {.noreturn.} =
  raise newException(XlsxAutofitError, message)

proc validate(options: XlsxAutofitOptions) =
  if options.padding < 0:
    failAutofit("autofit padding cannot be negative")
  if not (options.minWidth >= 0.0) or not (options.maxWidth >= options.minWidth) or
     options.maxWidth > 255.0:
    failAutofit("autofit column width range must be within 0 and 255")
  if not (options.rowHeight > 0.0) or options.rowHeight > MaxRowHeight:
    failAutofit("autofit line height must be within 0 and " & $MaxRowHeight)

proc maxDigitWidth(font: XlsxAutofitFont): int {.inline.} =
  ## Width of the widest decimal digit, taken from the embedded table.
  if font == afCalibri11: 7 else: 8

proc defaultWidth(font: XlsxAutofitFont): int {.inline.} =
  ## Advance width used for characters missing from the embedded table.
  maxDigitWidth(font)

proc nextCodepoint(text: string, pos: var int): uint32 =
  ## Decode one UTF-8 code point; invalid input becomes U+FFFD.
  let first = ord(text[pos])
  if first < 0x80:
    inc pos
    return uint32(first)
  var needed = 0
  var code = 0'u32
  if first >= 0xC2 and first <= 0xDF:
    needed = 1
    code = uint32(first and 0x1F)
  elif first >= 0xE0 and first <= 0xEF:
    needed = 2
    code = uint32(first and 0x0F)
  elif first >= 0xF0 and first <= 0xF4:
    needed = 3
    code = uint32(first and 0x07)
  else:
    inc pos
    return 0xFFFD'u32
  if pos + needed >= text.len:
    inc pos
    return 0xFFFD'u32
  for offset in 1 .. needed:
    let byte = ord(text[pos + offset])
    if (byte and 0xC0) != 0x80:
      inc pos
      return 0xFFFD'u32
    code = (code shl 6) or uint32(byte and 0x3F)
  inc pos, needed + 1
  if code > 0x10FFFF'u32 or (code >= 0xD800'u32 and code <= 0xDFFF'u32):
    return 0xFFFD'u32
  result = code

proc isWide(cp: uint32): bool {.inline.} =
  ## True for CJK and other full-width code points.
  (cp >= 0x1100'u32 and cp <= 0x115F'u32) or
  (cp >= 0x2E80'u32 and cp <= 0xA4CF'u32) or
  (cp >= 0xAC00'u32 and cp <= 0xD7A3'u32) or
  (cp >= 0xF900'u32 and cp <= 0xFAFF'u32) or
  (cp >= 0xFE10'u32 and cp <= 0xFE19'u32) or
  (cp >= 0xFE30'u32 and cp <= 0xFE6F'u32) or
  (cp >= 0xFF00'u32 and cp <= 0xFF60'u32) or
  (cp >= 0xFFE0'u32 and cp <= 0xFFE6'u32) or
  (cp >= 0x20000'u32 and cp <= 0x3FFFD'u32)

proc glyphWidth(cp: uint32, font: XlsxAutofitFont): int {.inline.} =
  ## Advance width in pixels for one code point.
  if cp >= 32'u32 and cp <= 126'u32:
    let encoded = if font == afCalibri11: Calibri11Widths else: Arial11Widths
    ord(encoded[int(cp - 32'u32)]) - 48
  elif isWide(cp):
    2 * defaultWidth(font)
  else:
    defaultWidth(font)

proc textPixelWidth*(text: string, font: XlsxAutofitFont = afCalibri11): int =
  ## Estimate the rendered width of `text` in pixels, ignoring line breaks.
  ##
  ## runnableExamples:
  ##   doAssert textPixelWidth("0000") == 28
  ##   doAssert textPixelWidth("256", afArial11) == 24
  var pos = 0
  while pos < text.len:
    let cp = nextCodepoint(text, pos)
    if cp != 10'u32 and cp != 13'u32:
      inc result, glyphWidth(cp, font)

proc textLineCount*(text: string): int =
  ## Count lines separated by LF, CR or CRLF; an empty text has one line.
  ##
  ## runnableExamples:
  ##   doAssert textLineCount("one\ntwo") == 2
  ##   doAssert textLineCount("one\r\ntwo\rthree") == 3
  result = 1
  var index = 0
  while index < text.len:
    if text[index] == '\r':
      inc result
      if index + 1 < text.len and text[index + 1] == '\n':
        inc index
    elif text[index] == '\n':
      inc result
    inc index

proc displayText*(cell: writestream.XlsxWriteCell): string =
  ## Text used by autofit for a streaming write cell.
  case cell.kind
  of writestream.wckText, writestream.wckRichText, writestream.wckError:
    cell.text
  of writestream.wckNumber:
    if cell.hasInteger:
      if cell.integerText.len > 0: cell.integerText
      else: numbers.formatInteger(cell.integer)
    else:
      numbers.formatNumber(cell.number)
  of writestream.wckBoolean:
    if cell.boolean: "TRUE" else: "FALSE"
  of writestream.wckEmpty:
    ""

proc columnWidthFromPixels*(pixels: int,
                            options: XlsxAutofitOptions = defaultAutofitOptions()): float =
  ## Convert a pixel width to Excel character units using the ECMA-376 formula.
  ##
  ## runnableExamples:
  ##   let options = XlsxAutofitOptions(minWidth: 0.0)
  ##   doAssert columnWidthFromPixels(56, options) == 8.7109375
  validate(options)
  let scaled = ((pixels + options.padding) * 256) div maxDigitWidth(options.font)
  result = clamp(float(scaled) / 256.0, options.minWidth, options.maxWidth)

proc autoFitColumnWidths*(header: openArray[string],
                          rows: openArray[seq[writestream.XlsxWriteCell]],
                          options: XlsxAutofitOptions = defaultAutofitOptions()): seq[float] =
  ## Return one fitted width per column, covering the header and every row.
  validate(options)
  var count = header.len
  for row in rows:
    count = max(count, row.len)
  if count == 0:
    return
  var pixels = newSeq[int](count)
  for index, label in header:
    pixels[index] = textPixelWidth(label, options.font)
  for row in rows:
    for index, cell in row:
      pixels[index] = max(pixels[index],
                          textPixelWidth(displayText(cell), options.font))
  result = newSeq[float](count)
  for index in 0 ..< count:
    result[index] = columnWidthFromPixels(pixels[index], options)

proc autoFitRowHeights*(rows: openArray[seq[writestream.XlsxWriteCell]],
                        options: XlsxAutofitOptions = defaultAutofitOptions()): seq[float] =
  ## Return one fitted height per row, based on explicit line breaks.
  validate(options)
  result = newSeqOfCap[float](rows.len)
  for row in rows:
    var lines = 1
    for cell in row:
      lines = max(lines, textLineCount(displayText(cell)))
    result.add min(float(lines) * options.rowHeight, MaxRowHeight)
