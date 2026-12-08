# Using `xlsx` 2.0.0

This release ships a new, ergonomic editor API (`xlsx/book/bookapi`) with
**1-based** indices that match Excel and A1 references. It replaces the older
DOM-style editor; the last tag with that API is `v1-legacy-final`.

## Editor API

```nim
import xlsx/book/bookapi

# Create a workbook and its first sheet.
var wb = newWorkbook("Sheet1")
let ws = wb.active

ws["A1"] = "Hello"        # A1 reference
ws[1, 2] = 42             # 1-based (row, col): B1
wb.save("out.xlsx")
wb.close()
```

Open, edit and save in place:

```nim
import xlsx/book/bookapi

var wb = openWorkbook("in.xlsx")
let ws = wb.active
echo ws["A1"].value.asString
ws["B2"] = 42
wb.save()                 # writes back to the opened path, atomically
wb.close()
```

`Value` exposes `asString`, `asFloat`, `asInt`, `asBool`, `asDateTime`
(`Option[DateTime]`), and `isNumber` / `isText` / `isEmpty` / `isDate`.

## Styles

Styles are immutable values, combined with `+`:

```nim
import xlsx/book/bookapi

ws["A1"].style = style(bold = true, size = 14.0, fill = "#DDDDDD")
ws["A1"].style = style(bold = true) + style(numFmt = "0.00")   # later wins
```

Styling works on created and opened workbooks: new records are appended to the
file's own `styles.xml`, keeping existing styles intact.

## Formulas

```nim
ws["B1"].formula = "SUM(A1:A2)"                       # "=" optional
ws["B2"].formula = "XLOOKUP(A1,A:A,B:B)"              # stored _xlfn.XLOOKUP(...)
ws["B3"].arrayFormula("SUM(A1:A2)", "B3:B4")          # CSE array formula
ws["B4"].dynamicFormula("UNIQUE(A1:A2)", "B4")        # dynamic array (cm="1")
```

## Structural edits

`insertRows` / `deleteRows` / `insertCols` / `deleteCols` take a **1-based**
position; cell formulas, merges, validations, conditional formats and table
ranges are rewritten automatically.

## Rows, columns, merges, freeze

```nim
ws.col("A").width = 20
ws.row(1).height = 30
ws.row(1).hidden = true
ws.range("A1:B2").merge()
ws.freeze(rows = 1)
```

## Protection and properties

```nim
ws.protectSheet(password = "pw")
wb.setTitle("Report")
wb.addCustomProperty("Department", "Finance")
```

## Streaming API (unchanged)

The streaming reader (`xlsx/reader`) and constant-memory writer (`xlsx/writer`)
keep their public surface. You can `import xlsx` for everything, or import the
specific modules you need.

## Errors

Errors derive from `XlsxError` (`XlsxFormatError`, `XlsxLimitError`,
`XlsxPasswordError`, `XlsxIoError`) in `xlsx/core/errors`.
