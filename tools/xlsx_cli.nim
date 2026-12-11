#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Small command-line utilities for XLSX files.
##
## Commands: `info`, `dump`, `to-csv`, `diff` and `validate`. Each command is a
## pure function returning text plus an exit code, so the same logic can be
## tested without spawning a process.
##
## runnableExamples:
##   doAssert xlCsvField("a,b") == "\"a,b\""
##   doAssert xlCsvField("plain") == "plain"

import std/[algorithm, math, os, sequtils, strutils, tables]
import ../src/xlsx/reader

type
  XlsxCliResult* = object
    ## Output and process status of one CLI command.
    text*: string
      ## Text written to stdout.
    code*: int
      ## Zero on success, one when two files differ, two on errors.

const
  HelpText = """
usage: xlsx_cli COMMAND [OPTIONS]

commands:
  info FILE                    show workbook and worksheet metadata
  dump FILE [--sheet S]        list cells as sheet, reference, type and value
  to-csv FILE [--sheet S] [--output FILE]
                               export one worksheet as CSV
  diff FILE FILE               compare cell values and formulas
  validate FILE                check readable cells and workbook structure

options:
  --sheet S                    worksheet name or one-based index
  --output FILE, -o FILE       CSV destination (default: stdout)
  -h, --help                   show this help

exit codes: 0 success, 1 files differ, 2 usage or read error
"""

proc xlCsvField*(value: string): string =
  ## Quote a CSV field when it contains a delimiter, quote or line break.
  ##
  ## runnableExamples:
  ##   doAssert xlCsvField("a\"b") == "\"a\"\"b\""
  if value.len == 0:
    return ""
  if value.find(',') < 0 and value.find('"') < 0 and
     value.find('\n') < 0 and value.find('\r') < 0:
    return value
  result = newStringOfCap(value.len * 2 + 2)
  result.add '"'
  for ch in value:
    if ch == '"':
      result.add "\"\""
    else:
      result.add ch
  result.add '"'

proc optionValue(args: seq[string], names: openArray[string]): string =
  ## Return the value of the first matching option.
  for index in 0 ..< args.high:
    if args[index] in names:
      return args[index + 1]
  ""

proc positionalArgs(args: seq[string]): seq[string] =
  ## Return arguments that are neither options nor option values.
  var index = 1
  while index < args.len:
    if args[index] in @["--sheet", "--output", "-o"]:
      inc index, 2
    elif args[index].startsWith("-"):
      inc index
    else:
      result.add args[index]
      inc index

proc selectSheet(reader: XlsxReader, selector: string): XlsxStreamSheet =
  ## Select a worksheet by one-based index or by exact name.
  if selector.len == 0:
    return reader.sheet(0)
  var index = 0
  try:
    index = parseInt(selector)
  except ValueError:
    return reader.sheet(selector)
  if index < 1 or index > reader.count:
    raise newException(ValueError, "sheet index out of range: " & selector)
  result = reader.sheet(index - 1)

proc infoText*(path: string): string =
  ## Describe the workbook, its worksheets and defined names.
  var reader = openReader(path)
  defer: reader.close()
  result = "file: " & path & "\n"
  result.add "sheets: " & $reader.count & "\n"
  for sheet in reader.sheets:
    result.add "sheet " & $sheet.index & ": " & sheet.name & " [" &
      $sheet.visibility & "]"
    if sheet.dimension.reference.len > 0:
      result.add " dimension=" & sheet.dimension.reference
    result.add "\n"
  result.add "defined names: " & $reader.definedNames.len & "\n"

proc dumpText*(path: string, selector = ""): string =
  ## List every populated cell as `sheet<TAB>reference<TAB>type<TAB>value`.
  var reader = openReader(path)
  defer: reader.close()
  let wanted = if selector.len > 0: selectSheet(reader, selector).name else: ""
  for sheet in reader.sheets:
    if wanted.len > 0 and sheet.name != wanted:
      continue
    for row in sheet.rows:
      for cell in row.cells:
        result.add sheet.name & "\t" & cell.reference & "\t" & $cell.kind &
          "\t" & cell.value
        if cell.formula.len > 0:
          result.add "\t=" & cell.formula
        result.add "\n"

proc csvText*(path: string, selector = ""): string =
  ## Export one worksheet as CSV, including empty rows and columns.
  var reader = openReader(path)
  defer: reader.close()
  let sheet = selectSheet(reader, selector)
  if sheet.dimension.lastCol >= 0:
    let columns = sheet.dimension.lastCol + 1
    var nextRow = 0
    for row in sheet.rows:
      while nextRow < row.index:
        result.add "\n"
        inc nextRow
      var values = newSeq[string](columns)
      for cell in row.cells:
        if cell.col < columns:
          values[cell.col] = cell.value
      for index, value in values:
        if index > 0:
          result.add ','
        result.add xlCsvField(value)
      result.add "\n"
      nextRow = row.index + 1
  else:
    var columns = 0
    var nextRow = 0
    for row in sheet.rows:
      while nextRow < row.index:
        result.add "\n"
        inc nextRow
      columns = max(columns, row.cells.len)
      var values = newSeq[string](columns)
      for cell in row.cells:
        values[cell.col] = cell.value
      for index, value in values:
        if index > 0:
          result.add ','
        result.add xlCsvField(value)
      result.add "\n"
      nextRow = row.index + 1

proc snapshot(cell: XlsxStreamCell): string =
  ## Compact representation of a cell used by `diff`.
  result = $cell.kind & ":" & cell.value
  if cell.formula.len > 0:
    result.add ":" & cell.formula

proc cellMap(path: string): Table[string, string] =
  ## Collect all non-empty cells keyed by sheet index and A1 reference.
  var reader = openReader(path)
  defer: reader.close()
  for sheet in reader.sheets:
    for row in sheet.rows:
      for cell in row.cells:
        if cell.isEmpty:
          continue
        result[$sheet.index & "!" & cell.reference] = snapshot(cell)

proc diffText*(leftPath, rightPath: string): XlsxCliResult =
  ## Compare cell values and formulas in workbook order.
  let left = cellMap(leftPath)
  let right = cellMap(rightPath)
  var keys = concat(left.keys.toSeq(), right.keys.toSeq())
  keys.sort()
  keys = keys.deduplicate()
  for key in keys:
    if not left.hasKey(key):
      result.text.add "added " & key & ": " & right[key] & "\n"
      result.code = 1
    elif not right.hasKey(key):
      result.text.add "removed " & key & ": " & left[key] & "\n"
      result.code = 1
    elif left[key] != right[key]:
      result.text.add "changed " & key & ": " & left[key] & " -> " &
        right[key] & "\n"
      result.code = 1
  if result.code == 0:
    result.text = "identical\n"

proc validateText*(path: string): XlsxCliResult =
  ## Read every cell and report structural or numeric problems.
  var cells = 0
  var sheets = 0
  var names: Table[string, bool]
  try:
    var reader = openReader(path)
    defer: reader.close()
    sheets = reader.count
    for sheet in reader.sheets:
      let key = sheet.name.toLowerAscii()
      if names.hasKey(key):
        result.text.add "duplicate sheet name: " & sheet.name & "\n"
        result.code = 2
      names[key] = true
      for row in sheet.rows:
        for cell in row.cells:
          inc cells
          if cell.kind == sctNumber:
            try:
              let value = parseFloat(cell.value)
              if classify(value) in {fcNan, fcInf, fcNegInf}:
                result.text.add "non-finite number at " & cell.reference & "\n"
                result.code = 2
            except ValueError:
              result.text.add "invalid number at " & cell.reference & "\n"
              result.code = 2
  except CatchableError as exc:
    result.text.add "read error: " & exc.msg & "\n"
    result.code = 2
  result.text.add "sheets: " & $sheets & " cells: " & $cells & "\n"
  if result.code == 0:
    result.text.add "valid\n"
  else:
    result.text.add "invalid\n"
    result.code = 2

proc runCli*(args: seq[string]): int =
  ## Dispatch one command from `commandLineParams()` and write its output.
  if args.len == 0 or args[0] in @["-h", "--help"]:
    stdout.write(HelpText)
    return 0
  let command = args[0].toLowerAscii()
  let positional = positionalArgs(args)
  try:
    case command
    of "info":
      if positional.len != 1:
        stderr.writeLine("xlsx_cli: info requires one file")
        return 2
      stdout.write(infoText(positional[0]))
    of "dump":
      if positional.len != 1:
        stderr.writeLine("xlsx_cli: dump requires one file")
        return 2
      stdout.write(dumpText(positional[0], optionValue(args, @["--sheet"])))
    of "to-csv":
      if positional.len != 1:
        stderr.writeLine("xlsx_cli: to-csv requires one file")
        return 2
      let text = csvText(positional[0], optionValue(args, @["--sheet"]))
      let destination = optionValue(args, @["--output", "-o"])
      if destination.len > 0:
        writeFile(destination, text)
      else:
        stdout.write(text)
    of "diff":
      if positional.len != 2:
        stderr.writeLine("xlsx_cli: diff requires two files")
        return 2
      let comparison = diffText(positional[0], positional[1])
      stdout.write(comparison.text)
      return comparison.code
    of "validate":
      if positional.len != 1:
        stderr.writeLine("xlsx_cli: validate requires one file")
        return 2
      let report = validateText(positional[0])
      stdout.write(report.text)
      return report.code
    else:
      stderr.writeLine("xlsx_cli: unknown command: " & command)
      return 2
  except CatchableError as exc:
    stderr.writeLine("xlsx_cli: " & exc.msg)
    return 2
  result = 0

when isMainModule:
  quit(runCli(commandLineParams()))
