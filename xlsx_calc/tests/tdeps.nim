## Unit tests for the xlsx_calc dependency graph.

import std/sequtils
import xlsx_calc

proc key(row, col: int, sheet = ""): XlsxCellKey =
  XlsxCellKey(sheet: sheet, row: row, col: col)

block: # single-cell references are collected
  let refs = formulaReferences("A1+B2", "Sheet1", rangeCells = false)
  doAssert refs.len == 2
  doAssert refs[0].row == 0 and refs[0].col == 0
  doAssert refs[1].row == 1 and refs[1].col == 1

block: # ranges expand to every cell when asked
  let refs = formulaReferences("SUM(A1:A3)", "Sheet1", rangeCells = true)
  doAssert refs.len == 3
  doAssert refs.mapIt(it.row) == @[0, 1, 2]

block: # other-sheet references carry the sheet name
  let refs = formulaReferences("Sheet2!A1", "Sheet1", rangeCells = false)
  doAssert refs.len == 1
  doAssert refs[0].sheet == "Sheet2"

block: # topological order puts dependencies first
  var graph: DependencyGraph
  # C1 = A1 + B1; B1 = A1; A1 is a leaf named as a dependency.
  graph.addDependency(key(0, 2, "S"), "A1+B1", "S")
  graph.addDependency(key(0, 1, "S"), "A1", "S")
  graph.addDependency(key(0, 0, "S"), "1", "S")   # A1 itself, a constant
  let order = graph.topologicalOrder()
  let a = key(0, 0, "S").keyText
  let b = key(0, 1, "S").keyText
  let c = key(0, 2, "S").keyText
  doAssert a in order
  doAssert order.find(b) > order.find(a)
  doAssert order.find(c) > order.find(b)

block: # a cycle is reported
  var graph: DependencyGraph
  graph.addDependency(key(0, 0, "S"), "A2", "S")   # A1 needs A2
  graph.addDependency(key(1, 0, "S"), "A1", "S")   # A2 needs A1
  var raised = false
  try:
    discard graph.topologicalOrder()
  except XlsxDependencyError:
    raised = true
  doAssert raised

block: # self-reference does not create an edge
  var graph: DependencyGraph
  graph.addDependency(key(0, 0, "S"), "A1", "S")
  doAssert graph.dependenciesOf(key(0, 0, "S")).len == 0
  doAssert graph.topologicalOrder() == @[key(0, 0, "S").keyText]

echo "tdeps: ok"
