## Unit tests for Phase 7.1a A1 reference rewriting.

import ../../src/xlsx/formula/refs

proc insertRow(at, count: int): XlsxRefEdit {.inline.} =
  XlsxRefEdit(axis: xraRow, operation: xroInsert, at: at, count: count)

proc deleteRow(at, count: int): XlsxRefEdit {.inline.} =
  XlsxRefEdit(axis: xraRow, operation: xroDelete, at: at, count: count)

proc insertCol(at, count: int): XlsxRefEdit {.inline.} =
  XlsxRefEdit(axis: xraCol, operation: xroInsert, at: at, count: count)

proc deleteCol(at, count: int): XlsxRefEdit {.inline.} =
  XlsxRefEdit(axis: xraCol, operation: xroDelete, at: at, count: count)

block: # cells shift on row inserts and deletes
  doAssert rewriteFormula("A1+A4:A5", insertRow(3, 2)) == "A1+A6:A7"
  doAssert rewriteFormula("A3+A6", deleteRow(3, 2)) == "A3+A4"
  doAssert rewriteFormula("A4", deleteRow(3, 2)) == "#REF!"

block: # deleted single cell becomes #REF!
  doAssert rewriteReference("B4", deleteRow(3, 2)) == "#REF!"

block: # absolute markers do not block structural shifts
  doAssert rewriteFormula("$A$1+$A$4", insertRow(3, 1)) == "$A$1+$A$5"
  doAssert rewriteFormula("$A$5", deleteRow(3, 1)) == "$A$4"
  doAssert rewriteFormula("$A$4", deleteRow(3, 1)) == "#REF!"
  doAssert rewriteFormula("A$4", insertRow(3, 1)) == "A$5"
  doAssert rewriteFormula("$A4", insertRow(0, 2)) == "$A6"

block: # column inserts and deletes
  doAssert rewriteFormula("C1:E5", insertCol(2, 1)) == "D1:F5"
  doAssert rewriteFormula("D1:F5", deleteCol(2, 1)) == "C1:E5"
  doAssert rewriteFormula("C1", deleteCol(2, 1)) == "#REF!"
  doAssert rewriteFormula("C1", insertRow(0, 1)) == "C2"

block: # ranges that get split or collapse
  doAssert rewriteReference("A1:A10", deleteRow(2, 3)) == "A1:A7"
  doAssert rewriteReference("A3:C3", deleteRow(2, 3)) == "#REF!"
  doAssert rewriteReference("A1:A3", deleteRow(2, 3)) == "A1:A2"
  doAssert rewriteReference("A5:A10", deleteRow(2, 3)) == "A3:A7"
  doAssert rewriteReference("B2:D5", deleteCol(2, 2)) == "B2:B5"

block: # whole row and column ranges
  doAssert rewriteReference("3:6", insertRow(3, 2)) == "3:8"
  doAssert rewriteReference("3:6", deleteRow(3, 2)) == "3:4"
  doAssert rewriteReference("3:3", deleteRow(2, 3)) == "#REF!"
  doAssert rewriteReference("C:D", insertCol(3, 1)) == "C:E"
  doAssert rewriteReference("C:E", deleteCol(2, 1)) == "C:D"

block: # strings and structured references are untouched
  doAssert rewriteFormula("\"A4\"&A4", insertRow(3, 1)) == "\"A4\"&A5"
  doAssert rewriteFormula("'Sheet A4'!A4", insertRow(3, 1)) == "'Sheet A4'!A4"
  doAssert rewriteFormula("Sales[Amount]+A4", insertRow(3, 1)) ==
    "Sales[Amount]+A5"
  doAssert rewriteFormula("SUM(A4)", insertRow(3, 1)) == "SUM(A5)"

block: # function names that look like references are untouched
  doAssert rewriteFormula("LOG10(A4)", insertRow(3, 1)) == "LOG10(A5)"
  doAssert rewriteFormula("SUM(A4)", insertRow(3, 1)) == "SUM(A5)"

block: # other-sheet references only shift when the sheet is named
  doAssert rewriteFormula("Sheet2!A4", insertRow(3, 1), "Sheet1") ==
    "Sheet2!A4"
  doAssert rewriteFormula("Sheet1!A4", insertRow(3, 1), "Sheet1") ==
    "Sheet1!A5"
  doAssert rewriteFormula("'Sheet 1'!A4", insertRow(3, 1), "Sheet 1") ==
    "'Sheet 1'!A5"
  doAssert rewriteFormula("sheet1!A4", insertRow(3, 1), "SHEET1") ==
    "sheet1!A5"

block: # external workbook references are untouched
  doAssert rewriteFormula("[Book.xlsx]Sheet1!A4", insertRow(3, 1), "Sheet1") ==
    "[Book.xlsx]Sheet1!A4"
  doAssert rewriteReference("[Book.xlsx]Sheet1!A4", insertRow(3, 1)) ==
    "[Book.xlsx]Sheet1!A4"

block: # unqualified reference after a qualified one is still rewritten
  doAssert rewriteFormula("Sheet2!A4+A4", insertRow(3, 1), "Sheet1") ==
    "Sheet2!A4+A5"

block: # multiple space-separated references (union operator)
  doAssert rewriteReference("A1:A2 A4:A5", insertRow(3, 1)) == "A1:A2 A5:A6"

block: # validation rejects bad edits
  var raised = false
  try:
    discard rewriteFormula("A1", insertRow(-1, 1))
  except XlsxRefEditError:
    raised = true
  doAssert raised

  raised = false
  try:
    discard rewriteFormula("A1", insertRow(0, 0))
  except XlsxRefEditError:
    raised = true
  doAssert raised

block: # shifts clamp at the Excel limits instead of overflowing
  doAssert rewriteReference("A1:A1048576", insertRow(0, 2)) ==
    "A3:A1048576"
  doAssert rewriteReference("A:A", insertCol(0, 3)) == "D:D"

block: # round-trip insert then delete restores the text
  let original = "SUM($A$1:$B$9)+Sheet2!C3*2"
  let inserted = rewriteFormula(original, insertRow(4, 3), "Sheet1")
  let restored = rewriteFormula(inserted, deleteRow(4, 3), "Sheet1")
  doAssert restored == original

echo "trefs: ok"
