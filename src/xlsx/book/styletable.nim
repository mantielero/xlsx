#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Deduplicating style table for the editor.
##
## Wraps the streaming writer's `XlsxFormatRegistry` (which deduplicates fonts,
## fills, borders, number formats and `cellXfs` records) and tracks how many
## `cellXfs` records already existed in an opened file. New formats registered
## by the editor therefore get ids that come *after* the existing ones, so cells
## that were not edited keep pointing at their original styles.
##
## Reading/writing the original `styles.xml` records byte-preservingly belongs to
## the serialization step; this module only manages the id space and dedupe.

import std/strutils
import ../writer/styles as writerStyles
import ../core/styles

type
  XlsxStyleTable* = ref object
    ## Style ids for the editor, built on top of a format registry.
    registry*: writerStyles.XlsxFormatRegistry
    baseCount*: int
      ## Number of `cellXfs` records that already exist in the opened file.
    nextId*: int
      ## Next `cellXfs` id to assign to a newly registered style.

proc newStyleTable*(existingCount = 1): XlsxStyleTable =
  ## Create a style table whose first new id is `existingCount`.
  ##
  ## `existingCount` is the number of `cellXfs` records in the opened file
  ## (1 for a brand-new workbook). Newly registered styles are numbered from
  ## there, so existing cell style indices remain valid.
  let base = max(1, existingCount)
  result = XlsxStyleTable(
    registry: writerStyles.newFormatRegistry(),
    baseCount: base,
    nextId: base)
  # Seed `cellXfs` so newly registered formats get ids from `base` onwards.
  result.registry.seedCounts(fontCount = 1, fillCount = 2, borderCount = 1,
                             xfCount = base, nextCustomNumFmt = 164)

proc existingCount*(table: XlsxStyleTable): int {.inline.} =
  ## Number of style records that pre-existed (not registered here).
  table.baseCount

proc count*(table: XlsxStyleTable): int {.inline.} =
  ## Total number of `cellXfs` records after the editor's additions.
  table.nextId

proc register*(table: XlsxStyleTable, style: Style): int =
  ## Return the id of `style`, registering it once (deduplicated).
  ##
  ## The default (empty) style is always id 0. A repeated style returns the same
  ## id it got the first time.
  if style == default(Style):
    return 0
  # The registry numbers `cellXfs` records from 1 (the default record is 0) and
  # `serialize` emits them in that same order, so its id is the cell style index.
  result = table.registry.registerFormat(style)
  if result >= table.nextId:
    table.nextId = result + 1

proc countTag(xml, element: string): int =
  ## The `count="..."` of the first `<element ...>` in `xml`, or 0.
  let open = xml.find("<" & element)
  if open < 0: return 0
  let gt = xml.find('>', open)
  if gt < 0: return 0
  let tag = xml[open .. gt]
  let at = tag.find("count=\"")
  if at < 0: return 0
  let start = at + "count=\"".len
  let stop = tag.find('"', start)
  if stop <= start: return 0
  try: parseInt(tag[start ..< stop]) except ValueError: 0

proc nextCustomNumFmtId(xml: string): int =
  ## One past the highest custom `numFmtId` in `styles.xml`.
  result = 164
  var i = 0
  while true:
    let p = xml.find("<numFmt ", i)
    if p < 0: break
    let gt = xml.find('>', p)
    if gt < 0: break
    let tag = xml[p .. gt]
    let at = tag.find("numFmtId=\"")
    if at >= 0:
      let start = at + "numFmtId=\"".len
      let stop = tag.find('"', start)
      if stop > start:
        try: result = max(result, parseInt(tag[start ..< stop]) + 1)
        except ValueError: discard
    i = gt + 1

proc newStyleTableFromXml*(stylesXml: string): XlsxStyleTable =
  ## Build a style table seeded from an opened file's `styles.xml`, so new
  ## records are numbered after the existing ones.
  result = XlsxStyleTable(registry: writerStyles.newFormatRegistry())
  let fonts = countTag(stylesXml, "fonts")
  let fills = countTag(stylesXml, "fills")
  let borders = countTag(stylesXml, "borders")
  let xfs = countTag(stylesXml, "cellXfs")
  result.registry.seedCounts(max(1, fonts), max(2, fills), max(1, borders),
                             max(1, xfs), nextCustomNumFmtId(stylesXml))
  result.baseCount = max(1, xfs)
  result.nextId = max(1, xfs)
