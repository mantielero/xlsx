#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Shared-string interning for the editor.
##
## Excel stores most worksheet text once in `xl/sharedStrings.xml` and refers to
## it by index from each cell (`t="s"`). The editor keeps a mutable string table:
## `intern` adds a string (or returns the index of an existing one), `addExisting`
## appends a string read from an opened file without deduplicating (preserving the
## original order), and `get`/`count` read it back.

import std/[tables]

type
  XlsxSharedStrings* = ref object
    ## Interned string table for a workbook.
    strings*: seq[string]
      ## Strings in index order (as stored in `sharedStrings.xml`).
    index*: Table[string, int]
      ## String to its first index, used to avoid duplicates on `intern`.
    hasRich*: seq[bool]
      ## Whether the string at each index carried rich-text runs when read.

proc newSharedStrings*(): XlsxSharedStrings =
  ## Create an empty string table.
  XlsxSharedStrings()

proc count*(sst: XlsxSharedStrings): int {.inline.} =
  ## Number of strings.
  sst.strings.len

proc get*(sst: XlsxSharedStrings, index: int): string =
  ## Return the string at `index`; raises `IndexDefect` when out of range.
  sst.strings[index]

proc isRich*(sst: XlsxSharedStrings, index: int): bool {.inline.} =
  ## Whether the entry at `index` held rich-text runs when it was read.
  index >= 0 and index < sst.hasRich.len and sst.hasRich[index]

proc addExisting*(sst: XlsxSharedStrings, value: string, rich = false) =
  ## Append a string read from a file, keeping its original index.
  sst.strings.add value
  sst.hasRich.add rich
  if value notin sst.index:
    sst.index[value] = sst.strings.len - 1

proc intern*(sst: XlsxSharedStrings, value: string): int =
  ## Return the index of `value`, adding it when new (deduplicating).
  let existing = sst.index.getOrDefault(value, -1)
  if existing >= 0:
    return existing
  result = sst.strings.len
  sst.strings.add value
  sst.hasRich.add false
  sst.index[value] = result

proc serializeBody*(sst: XlsxSharedStrings): string =
  ## `<si>` entries of `sharedStrings.xml` (without the enclosing `<sst>`).
  for value in sst.strings:
    result.add "<si><t"
    var preserve = value.len > 0 and
      (value[0] in {' ', '\t', '\n'} or value[^1] in {' ', '\t', '\n'})
    if preserve:
      result.add " xml:space=\"preserve\""
    result.add ">"
    for c in value:
      case c
      of '&': result.add "&amp;"
      of '<': result.add "&lt;"
      of '>': result.add "&gt;"
      else: result.add c
    result.add "</t></si>"
