## Benchmark eager vs deferred worksheet metadata loading.

import std/[cmdline, json, strutils, times]
import ../../src/xlsx/reader

proc elapsedMs(t0: float): float =
  (epochTime() - t0) * 1000.0

proc benchOne(path: string; mode: string): JsonNode =
  var opts = defaultReaderOptions()
  case mode
  of "eager":
    opts.readSheetMetadata = true
    opts.deferSheetMetadata = false
  of "deferred":
    opts.readSheetMetadata = true
    opts.deferSheetMetadata = true
  of "disabled":
    opts.readSheetMetadata = false
    opts.deferSheetMetadata = false
  else:
    quit "unknown mode: " & mode

  let tOpen0 = epochTime()
  let r = openReader(path, opts)
  let openMs = elapsedMs(tOpen0)

  var rows = 0
  var cells = 0
  var firstRowMs = -1.0
  let tIter0 = epochTime()
  for sheet in r.sheets:
    for row in sheet.rows:
      if firstRowMs < 0:
        firstRowMs = elapsedMs(tIter0)
      inc rows
      cells += row.cells.len
  let iterMs = elapsedMs(tIter0)
  if firstRowMs < 0:
    firstRowMs = iterMs

  var metaLoadedCount = 0
  let tMeta0 = epochTime()
  if mode != "disabled":
    for sheet in r.sheets:
      loadSheetMetadata(r, sheet)
      if metadataLoaded(sheet):
        inc metaLoadedCount
  let metaMs = elapsedMs(tMeta0)
  r.close()

  result = %*{
    "mode": mode,
    "openMs": openMs,
    "firstRowMs": firstRowMs,
    "iterMs": iterMs,
    "metaMs": metaMs,
    "totalNoMetaMs": openMs + iterMs,
    "totalWithMetaMs": openMs + iterMs + metaMs,
    "rows": rows,
    "cells": cells,
    "metaLoadedSheets": metaLoadedCount
  }

when isMainModule:
  if paramCount() < 2:
    quit "usage: bench_reader_deferred <file.xlsx> <eager|deferred|disabled>"
  echo $benchOne(paramStr(1), paramStr(2))
