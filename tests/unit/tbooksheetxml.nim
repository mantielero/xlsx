## Unit tests for the v2 editor worksheet XML load/serialize (PLAN-V2, 2b).

import std/[os, strutils]
import ../../src/xlsx/opc
import ../../src/xlsx/book/model
import ../../src/xlsx/book/sheetxml

func sameKind(a, b: XlsxCellKind): bool =
  ## Number and date cells are both numeric and may interchange on round-trip.
  a == b or (a in {xckNumber, xckDate} and b in {xckNumber, xckDate})

# ----------------------------------------------------------------------------
# Synthetic documents
# ----------------------------------------------------------------------------

block: # split keeps prefix and suffix verbatim
  let xml = "<worksheet><sheetData><row r=\"1\"><c r=\"A1\">" &
            "<v>1</v></c></row></sheetData><pageMargins/></worksheet>"
  let (prefix, body, suffix, ok) = splitSheetData(xml)
  doAssert ok
  doAssert prefix == "<worksheet><sheetData>"
  doAssert body == "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>"
  doAssert suffix == "<pageMargins/></worksheet>"

block: # self-closing sheetData
  let (prefix, body, suffix, ok) = splitSheetData("<worksheet><sheetData/></worksheet>")
  doAssert ok
  doAssert body.len == 0
  doAssert suffix == "</worksheet>"
  # A self-closing `<sheetData/>` is normalized to an open/close pair so a
  # rebuilt body can be injected between them.
  doAssert prefix == "<worksheet><sheetData>"

block: # serializer preserves prefix and suffix and rebuilds cells
  let xml = "<worksheet><sheetData><row r=\"1\">" &
            "<c r=\"A1\"><v>1</v></c></row></sheetData>" &
            "<pageMargins/></worksheet>"
  let doc = parseSheetXml(xml)
  doAssert doc.model.cell(0, 0).number == 1.0
  let serialized = serialize(doc)
  doAssert serialized.startsWith("<worksheet>")
  doAssert serialized.endsWith("<pageMargins/></worksheet>")
  doAssert "<c r=\"A1\"><v>1</v></c>" in serialized

block: # number, shared string, boolean, inline string and formula cells
  let xml = "<worksheet><sheetData><row r=\"1\">" &
            "<c r=\"A1\"><v>3.5</v></c>" &
            "<c r=\"B1\" t=\"s\"><v>7</v></c>" &
            "<c r=\"C1\" t=\"b\"><v>1</v></c>" &
            "<c r=\"D1\" t=\"inlineStr\"><is><t>hi</t></is></c>" &
            "<c r=\"E1\"><f>SUM(A1:A2)</f><v>9</v></c>" &
            "</row></sheetData></worksheet>"
  let doc = parseSheetXml(xml)
  doAssert doc.model.cell(0, 0).number == 3.5
  doAssert doc.model.cell(0, 1).kind == xckSharedString
  doAssert doc.model.cell(0, 1).stringIndex == 7
  doAssert doc.model.cell(0, 2).boolean
  doAssert doc.model.cell(0, 3).text == "hi"
  doAssert doc.model.cell(0, 4).formula == "SUM(A1:A2)"

  let serialized = serialize(doc)
  doAssert "<c r=\"A1\"><v>3.5</v></c>" in serialized
  doAssert "<c r=\"B1\" t=\"s\"><v>7</v></c>" in serialized
  doAssert "<c r=\"C1\" t=\"b\"><v>1</v></c>" in serialized
  doAssert "<c r=\"D1\" t=\"inlineStr\"><is><t>hi</t></is></is></c>" notin serialized
  doAssert "D1\" t=\"inlineStr\"><is><t>hi</t></is>" in serialized
  doAssert "<f>SUM(A1:A2)</f>" in serialized

block: # array and dynamic-array formula attributes survive
  let xml = "<worksheet><sheetData><row r=\"1\">" &
            "<c r=\"A1\"><f t=\"array\" ref=\"A1:A3\">X</f><v>0</v></c>" &
            "<c r=\"B1\" cm=\"1\"><f t=\"array\" ref=\"B1\">Y</f><v>0</v></c>" &
            "</row></sheetData></worksheet>"
  let doc = parseSheetXml(xml)
  doAssert doc.model.cell(0, 0).formulaArray
  doAssert doc.model.cell(0, 0).formulaRef == "A1:A3"
  doAssert doc.model.cell(0, 1).dynamicArray
  let serialized = serialize(doc)
  doAssert "<f t=\"array\" ref=\"A1:A3\">X</f>" in serialized
  doAssert "cm=\"1\"" in serialized

block: # serialize is idempotent
  let xml = "<worksheet><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c>" &
            "<c r=\"B1\" t=\"s\"><v>2</v></c></row></sheetData>" &
            "<mergeCells count=\"1\"><mergeCell ref=\"A1:B1\"/></mergeCells>" &
            "</worksheet>"
  let once = serialize(parseSheetXml(xml))
  let twice = serialize(parseSheetXml(once))
  doAssert once == twice

block: # text and attribute escaping
  let doc = parseSheetXml("<worksheet><sheetData/></worksheet>")
  var model = doc.model
  model.setCell(0, 0, XlsxCellValue(kind: xckInlineString, text: "a<b&c>d",
                                  stringIndex: -1))
  doAssert "<t>a&lt;b&amp;c&gt;d</t>" in serializeBody(model)

# ----------------------------------------------------------------------------
# Real corpus: parse every worksheet and check the model round-trips
# ----------------------------------------------------------------------------

proc repoRoot(): string =
  currentSourcePath().splitPath.head / ".." / ".."

block: # every fixture's first sheet parses and re-parses to the same model
  let root = repoRoot()
  var parsed = 0
  for path in walkDirRec(root / "tests" / "fixtures"):
    if not path.endsWith(".xlsx"):
      continue
    let pkg = openPackage(path)
    try:
      for rel in pkg.relationships("xl/workbook.xml"):
        if not rel.kind.endsWith("/worksheet"):
          continue
        let xml = pkg.readPart(rel.target)
        let doc = parseSheetXml(xml)
        inc parsed
        # Serialize and re-parse: the cell model must be identical.
        let serialized = serialize(doc)
        let doc2 = parseSheetXml(serialized)
        doAssert doc2.model.usedRowCount == doc.model.usedRowCount
        doAssert doc2.model.usedCellCount == doc.model.usedCellCount
        for row, col, value in doc.model.allCells:
          let other = doc2.model.cell(row, col)
          doAssert sameKind(other.kind, value.kind)
          doAssert other.number == value.number
          doAssert other.stringIndex == value.stringIndex
          doAssert other.text == value.text
          doAssert other.formula == value.formula
        break   # one sheet per workbook is enough for the model check
    finally:
      pkg.close()
  doAssert parsed > 0, "no worksheets were parsed"

echo "tbooksheetxml: ok"
