---
title: "Tutorial"
description: "Learn how to create, read, edit and stream Excel workbooks with xlsx."
---

This tutorial walks through the main workflows of `xlsx`: creating workbooks, reading and editing existing files, styling cells, working with formulas, and handling large datasets with the streaming API.

## Installation

Install the package with Nimble:

```bash
nimble install https://github.com/mantielero/xlsx
```

`xlsx` requires Nim 2.0.16 or newer. Its only dependencies are [zippy](https://github.com/guzba/zippy) (ZIP) and [nimcrypto](https://github.com/cheatfate/nimcrypto) (encryption/protection).

## Quick start

The ergonomic editor API lives in `xlsx/book/bookapi`. You can also `import xlsx` to get the full public API.

Indices are **1-based**, matching Excel: `sheet[1, 2]` means row 1, column 2 (`B1`).

```nim
import xlsx/book/bookapi

var workbook = newWorkbook("Hello")
let sheet = workbook.active

# Address cells by A1 reference or by 1-based (row, col).
sheet["A1"] = "English:"
sheet[1, 2] = "Hello"

sheet["A2"] = "Russian:"
sheet["B2"] = "Здравствуйте"

workbook.save("hello.xlsx")
workbook.close()
```

## Open, read and edit

Open an existing workbook, read values, modify cells, and save atomically. Calling `save()` with no path writes back to the file you opened.

```nim
import xlsx/book/bookapi

var workbook = openWorkbook("hello.xlsx")
let sheet = workbook.active

# Read a value. Value exposes asString/asFloat/asInt/asBool/asDateTime.
echo sheet["A1"].value.asString

# Write new values.
sheet["B2"] = 42
sheet["C2"] = true

workbook.save("hello-updated.xlsx")   # or save() to write in place
workbook.close()
```

`Value` also provides type checks: `isNumber`, `isText`, `isEmpty`, `isDate`, `isBoolean`, `isError`.

## Styles

Styles are immutable values that you compose with `+`. Later fields win when styles are combined.

```nim
import xlsx/book/bookapi

var workbook = newWorkbook("Styles")
let sheet = workbook.active

sheet["A1"] = "Report"
sheet["A1"].style = style(bold = true, size = 14.0, fill = "#DDEEFF")

# Combine styles.
sheet["B2"] = 12.5
sheet["B2"].style = style(bold = true) + style(numFmt = "0.00")

workbook.save("styles.xlsx")
workbook.close()
```

For full fidelity (fonts, borders, alignment, fills, named styles), use the style types from `xlsx/core/styles` and apply them with `cellStyle` / `Style(raw: ...)` as shown in the API reference.

## Ranges, merges and layout

Work with rectangular ranges, merge cells, and control row/column layout.

```nim
import xlsx/book/bookapi

var workbook = newWorkbook("Layout")
let sheet = workbook.active

sheet["A1"] = "Quarterly report"
sheet.range("A1:C1").merge()

sheet.col("A").width = 24
sheet.col("B").width = 12
sheet.row(1).height = 28

# Freeze the top row.
sheet.freeze(rows = 1)

workbook.save("layout.xlsx")
workbook.close()
```

## Formulas

Write formulas as strings (the leading `=` is optional). Excel 2010+ / dynamic-array function names are qualified automatically when needed.

```nim
import xlsx/book/bookapi

var workbook = newWorkbook("Formulas")
let sheet = workbook.active

sheet["A1"] = 10
sheet["A2"] = 20
sheet["B1"].formula = "SUM(A1:A2)"          # stored as a normal formula
sheet["B2"].formula = "XLOOKUP(A1,A:A,B:B)"  # qualified for storage

# Array and dynamic-array formulas.
sheet["C1"].arrayFormula("SUM(A1:A2*1)", "C1:C2")
sheet["D1"].dynamicFormula("UNIQUE(A1:A2)", "D1")

workbook.save("formulas.xlsx")
workbook.close()
```

## Structural edits

Insert or delete rows and columns with 1-based positions. Affected formulas, merged cells, validations, conditional formats and table ranges are rewritten automatically.

```nim
import xlsx/book/bookapi

var workbook = openWorkbook("report.xlsx")
let sheet = workbook.active

sheet.insertRows(2, 1)   # insert one row at row 2
sheet.deleteCols(3, 1)   # delete column C

workbook.save()
workbook.close()
```

## Streaming reader and writer

For large worksheets, use the streaming APIs to keep memory bounded.

### Constant-memory writer

```nim
import xlsx

var writer = openStreamingWriter("big.xlsx")
writer.writeRow(1, @[textCell("Name"), textCell("Score")])
writer.writeRow(2, @[textCell("Ada"), numberCell(42)])
writer.writeRow(3, @[textCell("Grace"), numberCell(99)])
writer.close()
```

The writer also supports array/dynamic-array formulas, validations, conditional formatting, tables, comments, images, charts, sheet protection and more. See the [writer API reference](../xlsx.html).

### Bounded-memory reader

```nim
import xlsx

var reader = openReader("big.xlsx")
for row in reader.sheet(0).rows:
  for cell in row.cells:
    if not cell.isEmpty:
      echo cell.value.asString
reader.close()
```

You can select how shared strings are handled (`ssmEager`, `ssmLazy`, `ssmMmap`) with `XlsxReaderOptions` when opening the reader.

## Typed mapping

Map Nim objects/tuples to rows with `writeObjects` / `readObjects`.

```nim
import xlsx/book/bookapi
import xlsx/book/objects

type Person = object
  name: string
  score: int

var wb = newWorkbook("People")
let ws = wb.active
ws.writeObjects("A1", @[Person(name: "Ada", score: 42)], header = true)
let people = readObjects(ws, "A1", Person, header = true)
wb.close()
```

## Document properties and protection

```nim
import xlsx/book/bookapi

var workbook = newWorkbook("Secure")
let sheet = workbook.active

workbook.setTitle("Quarterly report")
workbook.setCreator("Finance")
workbook.addCustomProperty("Department", "Finance")

sheet.protectSheet(password = "pw", allowFormatting = true)
workbook.protectWorkbook(password = "pw", lockStructure = true)

workbook.save("secure.xlsx")
workbook.close()
```

Password-encrypted workbooks (MS-OFFCRYPTO Agile 4.4) can be opened with:

```nim
let workbook = openWorkbook("secret.xlsx", password = "hunter2")
```

## Formula tools

`xlsx` ships formula utilities that do not evaluate formulas (evaluation lives in the separate `xlsx_calc` package).

```nim
import xlsx

# Tokenize and parse.
let tokens = tokenizeFormula("SUM(A1:A3)")
let tree = parseFormula("SUM(A1:A3)")

# Qualify Excel 2010+ / dynamic-array names for storage.
doAssert qualifyFormula("XLOOKUP(A1,B1,C1)") == "_xlfn.XLOOKUP(A1,B1,C1)"

# Rewrite references after inserting a row.
let edit = XlsxRefEdit(axis: xraRow, operation: xroInsert, at: 0, count: 1)
doAssert rewriteFormula("A1+A2", edit) == "A2+A3"
```

## Next steps

- Browse the [full API reference](../api/) generated from the embedded source documentation.
- See the [compatibility matrix](https://github.com/mantielero/xlsx/blob/main/docs/COMPAT.md) for read/write/preserve status per feature.
- Read [migrating to 2.0.0](https://github.com/mantielero/xlsx/blob/main/docs/MIGRATING.md) if you are coming from the old v1 API.
- Look at the [`examples/`](https://github.com/mantielero/xlsx/tree/main/examples) directory in the repository.
