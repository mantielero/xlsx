#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Appending editor styles to an opened file's `styles.xml`.
##
## The original part is preserved byte for byte; only the
## `<fonts>`/`<fills>`/`<borders>`/`<cellXfs>` element contents and their
## `count` attributes are rewritten to add the editor's new records (and
## `<numFmts>` is inserted when new custom formats are needed). Ids line up
## because the style table was seeded with the existing record counts, so the
## appended fragments get consecutive indices after the file's own.

import std/strutils
import ../writer/styles as writerStyles

proc attrValue(tag, name: string): string =
  ## The value of `name="..."` inside `tag`, or "".
  let at = tag.find(name & "=\"")
  if at < 0: return ""
  let start = at + name.len + 2
  let stop = tag.find('"', start)
  if stop <= start: return ""
  tag[start ..< stop]

proc withCount(tag, name: string, added: int): string =
  ## `tag` with `name="..."` incremented by `added` (or set to `added`).
  let current = attrValue(tag, name)
  let total = (if current.len > 0: parseInt(current) else: 0) + added
  let at = tag.find(name & "=\"")
  if at < 0:
    # Insert before the closing '>'.
    let close = tag.rfind('>')
    return tag[0 ..< close] & " " & name & "=\"" & $total & "\"" & tag[close .. ^1]
  let start = at + name.len + 2
  let stop = tag.find('"', start)
  tag[0 ..< start] & $total & tag[stop .. ^1]

proc appendInto(xml, element, fragment: string, added: int): string =
  ## Append `fragment` before `</element>` and bump its `count` by `added`.
  let openPat = "<" & element
  let open = xml.find(openPat)
  if open < 0:
    return xml
  let closeTag = "</" & element & ">"
  let close = xml.find(closeTag, open)
  if close < 0:
    return xml
  let gt = xml.find('>', open)
  let openTag = xml[open .. gt]
  let newOpen = withCount(openTag, "count", added)
  xml[0 ..< open] & newOpen & xml[gt + 1 ..< close] & fragment &
    xml[close .. ^1]

proc insertNumFmts(xml, fragment: string, added: int): string =
  ## Insert a `<numFmts>` block (or extend the existing one) before `<fonts>`.
  let existing = xml.find("<numFmts")
  if existing >= 0:
    return appendInto(xml, "numFmts", fragment, added)
  let fonts = xml.find("<fonts")
  if fonts < 0:
    return xml
  let numFmtBlock = "<numFmts count=\"" & $added & "\">" & fragment & "</numFmts>"
  xml[0 ..< fonts] & numFmtBlock & xml[fonts .. ^1]

proc spliceStylesXml*(original: string, registry: writerStyles.XlsxFormatRegistry): string =
  ## Merge the registry's newly appended records into `original`.
  result = original
  let numFmts = registry.appendedNumFmts()
  if numFmts.len > 0:
    result = insertNumFmts(result, numFmts, registry.addedNumFmtCount)
  let fonts = registry.appendedFonts()
  if fonts.len > 0:
    result = appendInto(result, "fonts", fonts, registry.addedFontCount)
  let fills = registry.appendedFills()
  if fills.len > 0:
    result = appendInto(result, "fills", fills, registry.addedFillCount)
  let borders = registry.appendedBorders()
  if borders.len > 0:
    result = appendInto(result, "borders", borders, registry.addedBorderCount)
  let xfs = registry.appendedXfs()
  if xfs.len > 0:
    result = appendInto(result, "cellXfs", xfs, registry.addedXfCount)
