#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Public entry point for the constant-memory writer modules.
##
## Writer modules are added here as Phase 3 progresses. The legacy
## `XlsxWorkbook.save` API remains available and unchanged.

import writer/styles
export styles
import writer/stream
export stream

runnableExamples:
  import std/[options, os]
  import xlsx/core/styles
  var registry = newFormatRegistry()
  doAssert registry.registerFormat(fontStyle(boldFont())) == 1
  let path = getTempDir() / "xl-writer-example.xlsx"
  var book = openStreamingWriter(path)
  book.writeRow(1, @[textCell("hello"), numberCell(42)])
  book.close()
  removeFile(path)
