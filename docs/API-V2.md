# API v2 (target for 2.0.0)

This document records the public surface of the v2 API. It reflects what the
`xlsx/book`, `xlsx/core` and `xlsx/stream` modules actually implement; signatures here
track the source.

Conventions:

- Indices are **1-based** (`(row, col)`), matching Excel and A1 references
  (`ws[3, 2]` is `B3`, `wb[1]` is the first sheet).
- `import xlsx` re-exports `core` + `book` + `stream`. Submodules can also be
  imported directly (`import xlsx/book/bookapi`, `import xlsx/reader`, ...).
- No compatibility shim with v1: see `docs/MIGRATING.md`.
- Style values are immutable and combine with `+`.
- Errors: `XlsxError` → `XlsxFormatError`, `XlsxLimitError`, `XlsxPasswordError`,
  `XlsxIoError` (`xlsx/core/errors`).

## Core (`xlsx/core`)

```nim
Value*   = object          ## kind: empty/number/text/bool/date/error
Style*, Font*, Fill*, Border*, Align*, NumFmt*, Color*   ## immutable style values
XlsxError* = object of CatchableError
XlsxFormatError*, XlsxLimitError*, XlsxPasswordError*, XlsxIoError* = object of XlsxError
```

`Value` accessors: `asString`, `asFloat`, `asInt`, `asBool`, `asDateTime`
(`Option[DateTime]`), `isNumber`, `isText`, `isEmpty`, `isDate`, `isBoolean`,
`isError`. String, numeric and boolean literals convert implicitly, so
`ws["A1"] = 42` works.

## Book (`xlsx/book/bookapi`) — create, read and edit

```nim
proc newWorkbook*(name = "Sheet1", kind = xckXlsx): Workbook
proc openWorkbook*(path: string, password = ""): Workbook
proc addSheet*(wb: Workbook, name: string): Sheet
proc `[]`*(wb: Workbook, index: int): Sheet        # 1-based
proc `[]`*(wb: Workbook, name: string): Sheet
proc active*(wb: Workbook): Sheet                  # first sheet
proc sheetCount*(wb: Workbook): int
proc save*(wb: Workbook, path = "")                # "" -> save in place (atomic)
proc close*(wb: Workbook)

proc `[]`*(ws: Sheet, a1: string): Cell
proc `[]`*(ws: Sheet, row, col: int): Cell         # 1-based
proc `[]`*(ws: Sheet, rc: (int, int)): Cell
proc `[]=`*(ws: Sheet, a1: string, v: Value)
proc value*(cell: Cell): Value
proc `[]=`*(cell: Cell, v: Value)
proc append*(ws: Sheet, values: varargs[Value])

proc range*(ws: Sheet, a1: string): Range
proc `[]=`*(r: Range, v: Value)                    # same value in every cell
proc put*(r: Range, values: openArray[Value])      # row-major
proc merge*(r: Range)
iterator cells*(r: Range): Cell

proc formula=`*(cell: Cell, f: string)             # "=" optional, _xlfn-qualified
proc formula*(cell: Cell): string
proc arrayFormula*(cell: Cell, f, range: string)
proc dynamicFormula*(cell: Cell, f, range: string)

proc style*(bold=false, italic=false, size=0.0,
            fill="", color="", numFmt=""): Style
proc `+`*(a, b: Style): Style
proc `style=`*(cell: Cell, s: Style)
proc `style=`*(r: Range, s: Style)                 # Style(raw: XlsxStyle(...)) for full fidelity

proc row*(ws: Sheet, r: int): RowHandle            # 1-based; .height/.hidden/.outlineLevel/.collapsed
proc col*(ws: Sheet, name: string): Column         # or col(ws, index)
proc `width=`*(c: Column, v: float)                # .hidden/.outlineLevel/.collapsed
proc freeze*(ws: Sheet, rows = 0, cols = 0)

proc insertRows*(ws: Sheet, at, count = 1)         # 1-based; rewrites formulas
proc deleteRows*(ws: Sheet, at, count = 1)
proc insertCols*(ws: Sheet, at, count = 1)
proc deleteCols*(ws: Sheet, at, count = 1)

proc addValidation*(ws: Sheet, v: XlsxValidation)
proc listValidation*(cells: string, source: openArray[string]): XlsxValidation
proc numberValidation*(cells: string, op: XlsxValidationOperator; low: string; high = ""): XlsxValidation
proc conditionalFormat*(ws: Sheet, sqref: string, rules: openArray[XlsxCfRuleSpec])
proc addTable*(ws: Sheet, ref, name: string, columns: openArray[string], ...)
proc addComment*(cell: Cell, text: string, author = "Author")
proc addImage*(ws: Sheet, cell: Cell | at: string, data: string, ...)

proc setTitle*(wb: Workbook, title: string)
proc setCreator*(wb: Workbook, creator: string)
proc setProperties*(wb: Workbook, p: XlsxDocProperties)
proc addCustomProperty*(wb: Workbook, name, value: string, kind = xdpText)
proc protectSheet*(ws: Sheet, password = "", allowFormatting=false, allowSorting=false, allowAutoFilter=false)
proc protectWorkbook*(wb: Workbook, password = "", lockStructure=true, lockWindows=false)

proc writeObjects*[T](ws: Sheet, at: string, items: seq[T], header = true)
proc readObjects*[T](ws: Sheet, at: string, header = true): seq[T]
```

## Streaming (`xlsx/stream`, `xlsx/reader`, `xlsx/writer`)

The streaming reader (`xlsx/reader`) and constant-memory writer (`xlsx/writer`) keep
their v1 signatures; the thin `xlsx/stream` facade adds:

```nim
proc streamWriter*(path: string): StreamWriter
proc addSheet*(w: StreamWriter, name: string): StreamSheet
proc append*(s: StreamSheet, values: varargs[Value])
proc close*(w: StreamWriter)
iterator streamRows*(path: string, sheet = ""): StreamRow
proc cellValue*(row: StreamRow, col: int): Value
```
