#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Formula evaluator for the `xl` library, packaged separately.
##
## `xlsx_calc` builds on the read-only formula parser in `xl/formula/parser`. It
## provides value types and coercions (`xlsx_calc/values`), an evaluator that walks
## the AST (`xlsx_calc/eval`), and a cell dependency graph (`xlsx_calc/deps`).
##
## It is not part of the `xl` core: depend on this package only when you need to
## compute formula results in Nim rather than in Excel.

import xlsx_calc/values
export values
import xlsx_calc/eval
export eval
import xlsx_calc/deps
export deps

runnableExamples:
  doAssert evaluateFormula("1+2*3").number == 7
  doAssert evaluateFormula("SUM(1,2,3)").number == 6
  doAssert evaluateFormula("IF(2>1,\"yes\",\"no\")").text == "yes"
