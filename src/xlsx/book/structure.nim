#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Structural edits (insert/delete rows and columns) for the editor.
##
## `insertRows`/`deleteRows`/`insertCols`/`deleteCols` shift the cells of a
## worksheet, rewrite the formulas of every cell so their references follow the
## moved data, and move merged ranges, frozen panes, column widths and row
## options accordingly. References to deleted cells become `#REF!` (through
## `xl/formula/refs`).

import std/[algorithm, strutils, tables]

import ../formula/refs
import ./model
import ./sheetxml

type
  XlsxStructureKind* = enum
    xsiInsertRow
    xsiDeleteRow
    xsiInsertCol
    xsiDeleteCol

proc editFor(kind: XlsxStructureKind, at1, count: int): XlsxRefEdit =
  ## The reference edit for a 1-based `at`.
  let zero = at1 - 1
  case kind
  of xsiInsertRow:
    XlsxRefEdit(axis: xraRow, operation: xroInsert, at: zero, count: count)
  of xsiDeleteRow:
    XlsxRefEdit(axis: xraRow, operation: xroDelete, at: zero, count: count)
  of xsiInsertCol:
    XlsxRefEdit(axis: xraCol, operation: xroInsert, at: zero, count: count)
  of xsiDeleteCol:
    XlsxRefEdit(axis: xraCol, operation: xroDelete, at: zero, count: count)

proc rewriteCellFormulas(model: XlsxSheetModel, edit: XlsxRefEdit, sheetName: string) =
  ## Rewrite every cell formula so references follow the structural edit.
  var updates: seq[(int, int, XlsxCellValue)]
  for row, col, cell in model.allCells:
    if cell.formula.len > 0:
      var updated = cell
      updated.formula = rewriteFormula(cell.formula, edit, sheetName)
      if updated.formulaRef.len > 0:
        updated.formulaRef = rewriteReference(cell.formulaRef, edit)
      updates.add (row, col, updated)
  for (row, col, cell) in updates:
    model.setCell(row, col, cell)

proc shiftMerges(doc: var XlsxSheetDocument, edit: XlsxRefEdit) =
  ## Move merged ranges with the edit; drop ones fully deleted.
  if doc.merges.len == 0:
    return
  var kept: seq[string]
  for m in doc.merges:
    let rewritten = rewriteReference(m, edit)
    if rewritten != "#REF!":
      kept.add rewritten
  doc.merges = kept
  doc.mergesDirty = true

proc shiftRowOptions(doc: var XlsxSheetDocument, edit: XlsxRefEdit) =
  ## Shift per-row presentation options for a row edit.
  if edit.axis != xraRow:
    return
  var moved = initTable[int, XlsxRowOptions]()
  var keys: seq[int]
  for k in doc.rowOptions.keys: keys.add k
  keys.sort()
  for row in keys:
    let opts = doc.rowOptions[row]
    if edit.operation == xroInsert:
      if row < edit.at: moved[row] = opts
      else: moved[row + edit.count] = opts
    else:
      if row < edit.at: moved[row] = opts
      elif row >= edit.at + edit.count: moved[row - edit.count] = opts
      # rows inside the deleted span are dropped
  doc.rowOptions = moved

proc shiftColumnWidths(doc: var XlsxSheetDocument, edit: XlsxRefEdit) =
  ## Shift column formats for a column edit.
  if edit.axis != xraCol:
    return
  var kept: seq[XlsxColumnWidth]
  for item in doc.columnWidths.mitems:
    if edit.operation == xroInsert:
      if item.col >= edit.at: item.col += edit.count
      kept.add item
    else:
      if item.col < edit.at: kept.add item
      elif item.col >= edit.at + edit.count:
        item.col -= edit.count
        kept.add item
      # columns inside the deleted span are dropped
  doc.columnWidths = kept

proc shiftFreeze(doc: var XlsxSheetDocument, edit: XlsxRefEdit) =
  ## Clamp frozen panes to the remaining rows/columns.
  if edit.operation == xroDelete:
    if edit.axis == xraRow and doc.freezeRows > edit.at:
      doc.freezeRows = max(0, doc.freezeRows - edit.count)
    elif edit.axis == xraCol and doc.freezeCols > edit.at:
      doc.freezeCols = max(0, doc.freezeCols - edit.count)
  elif edit.operation == xroInsert:
    if edit.axis == xraRow and doc.freezeRows >= edit.at:
      doc.freezeRows += edit.count
    elif edit.axis == xraCol and doc.freezeCols >= edit.at:
      doc.freezeCols += edit.count

proc rewriteSqrefList(sqref: string, edit: XlsxRefEdit): string =
  ## Rewrite a comma-separated A1 list, dropping entries that became invalid.
  var parts: seq[string]
  for part in sqref.split(','):
    let p = part.strip
    if p.len == 0: continue
    let rewritten = rewriteReference(p, edit)
    if rewritten != "#REF!":
      parts.add rewritten
  parts.join(",")

proc shiftValidations(doc: var XlsxSheetDocument, edit: XlsxRefEdit) =
  ## Rewrite data-validation `sqref`/formulas for a structural edit.
  for v in doc.validations.mitems:
    v.sqref = rewriteSqrefList(v.sqref, edit)
    if v.formula1.len > 0 and v.formula1[0] != '"':
      v.formula1 = rewriteReference(v.formula1, edit)
    if v.formula2.len > 0:
      v.formula2 = rewriteReference(v.formula2, edit)

proc shiftConditionalFormats(doc: var XlsxSheetDocument, edit: XlsxRefEdit) =
  ## Rewrite conditional-formatting `sqref` and formulas.
  for cf in doc.conditionalFormats.mitems:
    cf.sqref = rewriteSqrefList(cf.sqref, edit)
    for r in cf.rules.mitems:
      for f in r.formulas.mitems:
        f = rewriteReference(f, edit)

proc shiftTables(doc: var XlsxSheetDocument, edit: XlsxRefEdit) =
  ## Rewrite table `reference` ranges.
  for t in doc.tables.mitems:
    if t.reference.len > 0:
      let rewritten = rewriteReference(t.reference, edit)
      if rewritten != "#REF!":
        t.reference = rewritten

proc applyStructure*(doc: var XlsxSheetDocument, kind: XlsxStructureKind,
                     at, count: int, sheetName = "") =
  ## Apply an insert/delete of `count` rows or columns at 1-based `at`.
  if count < 1:
    raise newException(ValueError, "structural edit count must be positive")
  let edit = editFor(kind, at, count)
  # Rewrite formulas first, while cell coordinates are still original.
  doc.model.rewriteCellFormulas(edit, sheetName)
  case kind
  of xsiInsertRow:
    doc.model.insertRow(edit.at, count)
  of xsiDeleteRow:
    doc.model.deleteRow(edit.at, count)
  of xsiInsertCol:
    doc.model.insertColumn(edit.at, count)
  of xsiDeleteCol:
    doc.model.deleteColumn(edit.at, count)
  doc.suffixEdits.add edit
  doc.shiftMerges(edit)
  doc.shiftRowOptions(edit)
  doc.shiftColumnWidths(edit)
  doc.shiftFreeze(edit)
  doc.shiftValidations(edit)
  doc.shiftConditionalFormats(edit)
  doc.shiftTables(edit)
