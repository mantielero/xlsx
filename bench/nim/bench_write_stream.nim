## Write one configurable dataset with the constant-memory streaming writer.
##
## Usage: bench_write_stream numbers|strings|dates FILE.xlsx \
##   [ROWS] [inline|shared] [stored|deflated] [BLOCK_MIB] [THREADS]

import std/[cmdline, monotimes, strutils, times]
import ../../src/xlsx
import ../../src/xlsx/zipdeflate

const Cols = 10

proc main() =
  if paramCount() notIn {2, 3, 4, 5, 6, 7}:
    raise newException(ValueError,
      "usage: bench_write_stream numbers|strings|dates FILE.xlsx [ROWS] " &
      "[inline|shared] [stored|deflated] [BLOCK_MIB] [THREADS]")
  let
    kind = paramStr(1)
    path = paramStr(2)
    rows = if paramCount() >= 3: parseInt(paramStr(3)) else: 1_000_000
    mode = (if paramCount() >= 4 and paramStr(4) == "shared":
              wsmSharedTemp else: wsmInline)
    compression = paramCount() < 5 or paramStr(5) != "stored"
    blockSize = (if paramCount() >= 6: parseInt(paramStr(6)) * 1024 * 1024
                 else: DefaultDeflateBlockSize)
    threads = (if paramCount() >= 7: parseInt(paramStr(7)) else: 0)

  let started = getMonoTime()
  var writer = openStreamingWriter(path, "Sheet1", XlsxWriteOptions(
    stringMode: mode, compression: compression,
    compressionBlockSize: blockSize, compressionThreads: threads))
  for row in 0 ..< rows:
    writer.beginRow(row + 1)
    for col in 0 ..< Cols:
      case kind
      of "numbers":
        writer.writeCell(col + 1, numberCell(row * Cols + col))
      of "strings":
        writer.writeCell(col + 1, textCell("value-" & $row & "-" & $col))
      of "dates":
        writer.writeCell(col + 1,
          numberCell(40000.0 + row.float + col.float / Cols.float))
      else:
        raise newException(ValueError, "unknown dataset: " & kind)
    writer.endRow()
  writer.close()
  echo "elapsed_s ", (getMonoTime() - started).inNanoseconds.float / 1_000_000_000.0

main()
