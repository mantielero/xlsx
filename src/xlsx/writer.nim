#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

## Public entry point for the constant-memory writer modules.
##
## Writer modules are added here as Phase 3 progresses. The legacy
## `XlWorkbook.save` API remains available and unchanged.

import writer/styles
export styles
import writer/stream
export stream

runnableExamples:
  import std/[options, os]
  import xlsx/core/styles
  var registry = newFormatRegistry()
  doAssert registry.registerFormat(
    Style(font: Font(bold: some(true)))) == 1
  let path = getTempDir() / "xl-writer-example.xlsx"
  var book = openStreamingWriter(path)
  book.writeRow(1, @[textCell("hello"), numberCell(42)])
  book.close()
  removeFile(path)
