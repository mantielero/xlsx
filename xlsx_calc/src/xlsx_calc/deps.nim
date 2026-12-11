#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Cell dependency graph for the `xlsx_calc` package.
##
## `formulaReferences` lists the cells a formula reads, which is enough to build
## a dependency graph and recalculate cells in topological order. The graph keys
## cells by `sheet!row:col` so it works across worksheets.

import std/tables
import xlsx/formula/parser

type
  XlsxCellKey* = object
    ## Identity of one cell in the dependency graph.
    sheet*: string
      ## Sheet name; empty means the formula's own sheet.
    row*: int
      ## Zero-based row.
    col*: int
      ## Zero-based column.

  XlsxDependencyError* = object of CatchableError
    ## Raised when the graph cannot be ordered (a circular reference).

proc keyText*(key: XlsxCellKey): string {.inline.} =
  ## Stable text form of `key`, used in error messages.
  (if key.sheet.len > 0: key.sheet else: "<self>") & "!" & $key.row & ":" &
    $key.col

proc sameCell*(a, b: XlsxCellKey): bool {.inline.} =
  a.sheet == b.sheet and a.row == b.row and a.col == b.col

proc collectCells(node: XlsxFormulaNode, sheet, ownSheet: string,
                  into: var seq[XlsxCellKey]) =
  if node == nil: return
  case node.kind
  of xfnReference:
    let r = node.reference
    let target = if r.sheet.len > 0: r.sheet else: ownSheet
    case r.kind
    of xfrCell, xfrR1C1:
      into.add XlsxCellKey(sheet: target, row: r.firstRow, col: r.firstCol)
    of xfrCellRange:
      for row in r.firstRow .. r.lastRow:
        for col in r.firstCol .. r.lastCol:
          into.add XlsxCellKey(sheet: target, row: row, col: col)
    of xfrColRange:
      discard
        # Whole-column ranges are unbounded; the caller supplies resolved values
        # through the evaluation context, so they are not expanded here.
    of xfrRowRange:
      discard
    of xfrStructured:
      discard
  of xfnBinary:
    collectCells(node.left, sheet, ownSheet, into)
    collectCells(node.right, sheet, ownSheet, into)
  of xfnUnary, xfnPostfix, xfnParenthesized:
    collectCells(node.operand, sheet, ownSheet, into)
  of xfnFunction:
    for arg in node.args:
      collectCells(arg, sheet, ownSheet, into)
  of xfnArray:
    for row in node.rows:
      for item in row:
        collectCells(item, sheet, ownSheet, into)
  else:
    discard

proc collectSingleCells(node: XlsxFormulaNode, ownSheet: string,
                        into: var seq[XlsxCellKey]) =
  if node == nil: return
  case node.kind
  of xfnReference:
    let r = node.reference
    if r.kind in {xfrCell, xfrR1C1}:
      let target = if r.sheet.len > 0: r.sheet else: ownSheet
      into.add XlsxCellKey(sheet: target, row: r.firstRow, col: r.firstCol)
  of xfnBinary:
    collectSingleCells(node.left, ownSheet, into)
    collectSingleCells(node.right, ownSheet, into)
  of xfnUnary, xfnPostfix, xfnParenthesized:
    collectSingleCells(node.operand, ownSheet, into)
  of xfnFunction:
    for arg in node.args:
      collectSingleCells(arg, ownSheet, into)
  of xfnArray:
    for row in node.rows:
      for item in row:
        collectSingleCells(item, ownSheet, into)
  else:
    discard

proc formulaReferences*(formula, ownSheet: string,
                        rangeCells: bool = true): seq[XlsxCellKey] =
  ## Cells `formula` reads directly. Range references are expanded to every cell
  ## when `rangeCells` is true.
  let tree = parseFormula(formula)
  if rangeCells:
    collectCells(tree, ownSheet, ownSheet, result)
  else:
    collectSingleCells(tree, ownSheet, result)

type
  DependencyGraph* = object
    ## Directed graph of cell dependencies.
    edges*: Table[string, seq[string]]
      ## `keyText` of a cell mapped to the `keyText` of the cells it needs.

proc addDependency*(graph: var DependencyGraph, dependent: XlsxCellKey,
                    formula, ownSheet: string) =
  ## Record that `dependent` needs the cells read by `formula`.
  let dependentKey = dependent.keyText
  if dependentKey notin graph.edges:
    graph.edges[dependentKey] = @[]
  for dep in formulaReferences(formula, ownSheet, rangeCells = false):
    let key = dep.keyText
    if key == dependentKey:
      continue
    if key notin graph.edges[dependentKey]:
      graph.edges[dependentKey].add key

proc dependenciesOf*(graph: DependencyGraph, cell: XlsxCellKey): seq[string] =
  ## The `keyText` of the cells `cell` depends on.
  graph.edges.getOrDefault(cell.keyText, @[])

proc topologicalOrder*(graph: DependencyGraph): seq[string] =
  ## Return `keyText` values so that dependencies come before dependents.
  ##
  ## Raises `XlsxDependencyError` when the graph contains a cycle.
  var
    state: Table[string, int] # 0 = unvisited, 1 = visiting, 2 = done
    order: seq[string]

  proc visit(key: string) =
    let current = state.getOrDefault(key, 0)
    if current == 1:
      raise newException(XlsxDependencyError, "circular reference at " & key)
    if current == 2:
      return
    state[key] = 1
    for dep in graph.edges.getOrDefault(key, @[]):
      visit(dep)
    state[key] = 2
    order.add key

  for key in graph.edges.keys:
    visit(key)
  order
