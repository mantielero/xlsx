#====================================================================
#
#         xlsx - Open XML Spreadsheet (Excel) Library for Nim
#
#====================================================================

# Example source: https://www.gemboxsoftware.com/spreadsheet/examples/c-sharp-vb-net-excel-style-formatting/202

import xlsx/book/bookapi
import xlsx/core/styles

var workbook = newWorkbook("Styles")
let sheet = workbook.active

sheet.col(1).width = 30
sheet.col(2).width = 35

# Header row.
sheet["A1"] = "Style"
sheet["B1"] = "Result"
var headerFont = Font()
headerFont.size = 15.0
headerFont.hasBold = true
headerFont.bold = true
headerFont.color = initColor("44546A")
let headerBorder = Border(bottom: Side(style: bsThick, color: initColor("4472C4")))
let headerStyle = cellStyle(Style(font: headerFont, border: headerBorder))
sheet["A1"].style = headerStyle
sheet["B1"].style = headerStyle

proc setRow(row: int, label: string) =
  sheet[row, 1] = label

proc alignmentStyle(a: Alignment): CellStyle =
  cellStyle(Style(alignment: a))

var row = 2

let side = Side(style: bsThin, color: initColor("FC0101"))
setRow(row, "border")
sheet[row, 2].style = cellStyle(Style(border: Border(
  left: side, right: side, top: side, bottom: side, diagonal: side,
  hasDiagonalUp: true, diagonalUp: true, hasDiagonalDown: true,
  diagonalDown: true)))

row += 2
setRow(row, "fill.patternFill")
sheet[row, 2].style = cellStyle(Style(fill: Fill(kind: fkPattern, pattern: Pattern(
  kind: pkLightGrid, fgColor: initColor("FF00B050"),
  bgColor: initColor("FFFFFF00")))))

row += 2
setRow(row, "font.color")
sheet[row, 2] = "Color(rgb: 0070C0)"
var colorFont = Font()
colorFont.color = initColor("0070C0")
sheet[row, 2].style = cellStyle(Style(font: colorFont))

row += 2
setRow(row, "font.italic")
sheet[row, 2] = "true"
sheet[row, 2].style = style(italic = true)

row += 2
setRow(row, "font.name")
sheet[row, 2] = "Comic Sans MS"
var namedFont = Font()
namedFont.name = "Comic Sans MS"
sheet[row, 2].style = cellStyle(Style(font: namedFont))

row += 2
setRow(row, "font.vertAlign")
sheet[row, 2] = "superscript"
var superFont = Font()
superFont.vertAlign = vaSuperscript
sheet[row, 2].style = cellStyle(Style(font: superFont))

row += 2
setRow(row, "font.size")
sheet[row, 2] = "18.0"
sheet[row, 2].style = style(size = 18.0)

row += 2
setRow(row, "font.strike")
sheet[row, 2] = "true"
var strikeFont = Font()
strikeFont.hasStrike = true
strikeFont.strike = true
sheet[row, 2].style = cellStyle(Style(font: strikeFont))

row += 2
setRow(row, "font.underline")
sheet[row, 2] = "double"
var underlineFont = Font()
underlineFont.underline = ulDouble
sheet[row, 2].style = cellStyle(Style(font: underlineFont))

row += 2
setRow(row, "font.bold")
sheet[row, 2] = "true"
sheet[row, 2].style = style(bold = true)

row += 2
setRow(row, "alignment.horizontal")
sheet[row, 2] = "center"
var centerAlign = Alignment()
centerAlign.hasHorizontal = true
centerAlign.horizontal = haCenter
sheet[row, 2].style = alignmentStyle(centerAlign)

row += 2
setRow(row, "alignment.indent")
sheet[row, 2] = "five"
var indented = Alignment()
indented.hasIndent = true
indented.indent = 5
sheet[row, 2].style = alignmentStyle(indented)

row += 2
setRow(row, "alignment.verticalText")
sheet[row, 2] = "true"
var verticalText = Alignment()
verticalText.hasTextRotation = true
verticalText.textRotation = 255
verticalText.verticalText = true
sheet[row, 2].style = alignmentStyle(verticalText)

row += 2
setRow(row, "numFmt.code")
sheet[row, 2] = 1234
sheet[row, 2].style = style(numFmt = "#.##0,00 [$Krakozhian Money Units]")

row += 2
setRow(row, "alignment.textRotation")
sheet[row, 2] = "35 degrees up"
var rotated = Alignment()
rotated.hasTextRotation = true
rotated.textRotation = 35
sheet[row, 2].style = alignmentStyle(rotated)

row += 2
setRow(row, "alignment.shrinkToFit")
sheet[row, 2] = "This property is set to true so this text appears shrunk."
var shrunk = Alignment()
shrunk.hasShrinkToFit = true
shrunk.shrinkToFit = true
sheet[row, 2].style = alignmentStyle(shrunk)

row += 2
setRow(row, "alignment.vertical")
sheet[row, 2] = "top"
var topAlign = Alignment()
topAlign.hasVertical = true
topAlign.vertical = vcTop
sheet[row, 2].style = alignmentStyle(topAlign)
sheet.row(row).height = 35.0

row += 2
setRow(row, "alignment.wrapText")
sheet[row, 2] = "This property is set to true so this text appears broken into " &
  "multiple lines."
var wrapped = Alignment()
wrapped.hasWrapText = true
wrapped.wrapText = true
sheet[row, 2].style = alignmentStyle(wrapped)

workbook.save("styles.xlsx")  # persisted example
workbook.close()
