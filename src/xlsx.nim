#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

## Public entry point for the `xl` package.
##
## `import xlsx` re-exports the whole public API:
##
## - `xl/book/bookapi` — the ergonomic editor façade (1-based `Workbook`,
##   `Sheet`, `Cell`, `Range`, `Value`, `Style`; `newWorkbook`, `openWorkbook`,
##   `save`; styles, formulas, structural edits, validations, conditional
##   formatting, tables, comments, images, protection, document properties);
## - `xl/reader` — the streaming reader (`openReader`, `sheet.rows`);
## - `xl/writer` — the constant-memory streaming writer (`openStreamingWriter`,
##   `writeRow`, `close`);
## - `xl/typemap` — `toSheet`/`fromSheet` typed mapping;
## - `xl/richtext`, `xl/styles`, `xl/protection` — rich strings, the style
##   document and protection hash helpers;
## - `xl/formula/refs`, `xl/formula/future`, `xl/formula/parser` — A1 reference
##   rewriting, `_xlfn.`/`_xlws.`/`_xlpm.` qualification and the formula
##   tokenizer/parser;
## - `xl/zipio`, `xl/opc`, `xl/offcrypto` — ZIP, OPC and MS-OFFCRYPTO layers.
##
## Formula evaluation is a separate package, `xlsx_calc`.

import xlsx/core/errors
export errors
import xlsx/core/styles
export styles
import xlsx/core/refs
export refs
import xlsx/book/bookapi
export bookapi
import xlsx/reader
export reader
import xlsx/writer
export writer
import xlsx/typemap
export typemap
import xlsx/util/autofit
export autofit
import xlsx/richtext
export richtext
import xlsx/styles
export styles
import xlsx/features/imagedims
export imagedims
import xlsx/offcrypto
export offcrypto
import xlsx/protection
export protection
import xlsx/formula/refs
export refs
import xlsx/formula/future
export future
import xlsx/formula/parser
export parser

runnableExamples:
  import std/os
  let path = getTempDir() / "xl-public-entry.xlsx"
  var workbook = newWorkbook("Sheet1")
  workbook.active["A1"] = "Hello"
  workbook.save(path)
  workbook.close()
