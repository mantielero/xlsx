#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Bounded-memory DEFLATE blocks for streamed ZIP entries.
##
## `zippy` exposes whole-buffer compression only. Its block encoder does not
## carry matches across a 4 MiB boundary, so each block can be compressed on
## its own and the resulting blocks can be joined into one DEFLATE stream:
## `BFINAL` is cleared in every non-final block and an empty stored block is
## appended to realign the bit stream. Two marker lengths are needed because
## the final Huffman symbol may end one to eight bits before a byte boundary.
## The marker is chosen by inflating the candidate with the small-buffer
## streaming decoder from `zipio`, which also verifies length and CRC32.
##
## This module is adapted from the compression rules of `zippy` 0.10.20
## (MIT license, Copyright (c) Ryan Oldenburg).

import zippy
import ./zipio

runnableExamples:
  import std/strutils
  import zippy
  let first = repeat("a", 100)
  let second = repeat("b", 100)
  let stream =
    nonFinalBlock(cast[pointer](first[0].addr), first.len,
                  DefaultDeflateLevel) &
    finalBlock(cast[pointer](second[0].addr), second.len,
               DefaultDeflateLevel)
  doAssert uncompress(stream, dfDeflate) == first & second

const
  DefaultDeflateLevel* = DefaultCompression
    ## Compression level used by the streaming worksheet writer.
  DefaultDeflateBlockSize* = 1024 * 1024
    ## Block size used by the streaming writer. `zippy` can encode up to
    ## 4 MiB per block; 1 MiB was chosen because 8 workers were as fast and
    ## used substantially less memory than 4 MiB blocks in `bench/RESULTS.md`.
  EmptyFinalBlock* = "\x01\x00\x00\xff\xff"
    ## BFINAL=1, stored block type, length 0, complement 0xffff.
  EmptyNonFinalBlock* = "\x00\x00\x00\xff\xff"
    ## BFINAL=0, stored block type, length 0, complement 0xffff.
  ShortMarker = "\x00\x00\xff\xff"
    ## Empty stored block when the previous code ends at most five bits into
    ## its final byte.
  LongMarker = "\x00\x00\x00\xff\xff"
    ## Empty stored block when the previous code ends in the last two bits of
    ## its final byte, or exactly on a byte boundary.

proc finalBlock*(source: pointer, length, level: int): string =
  ## Compress one block with the final-block bit set.
  if length < 0:
    raise newException(ZippyError, "negative DEFLATE block length")
  if length == 0:
    return EmptyFinalBlock
  compress(source, length, level, dfDeflate)

proc nonFinalBlock*(source: pointer, length, level: int): string =
  ## Compress one block with the final-block bit cleared and a realigning
  ## empty stored block appended.
  if length < 0:
    raise newException(ZippyError, "negative DEFLATE block length")
  if length == 0:
    return EmptyNonFinalBlock
  var payload = compress(source, length, level, dfDeflate)
  if payload.len == 0:
    raise newException(ZippyError, "empty DEFLATE payload for a non-empty block")
  payload[0] = chr(byte(payload[0]) and 0xfe'u8)
  let
    expectedCrc = zipCrc32Ptr(source, length)
    emptyFinal = EmptyFinalBlock
  for marker in [ShortMarker, LongMarker]:
    let candidateLen = payload.len + marker.len
    var stream = newString(candidateLen + emptyFinal.len)
    copyMem(stream[0].addr, payload[0].addr, payload.len)
    copyMem(stream[payload.len].addr, marker[0].addr, marker.len)
    copyMem(stream[candidateLen].addr, emptyFinal[0].addr, emptyFinal.len)
    if validateDeflateStream(
        cast[ptr UncheckedArray[byte]](stream[0].addr), stream.len,
        length, expectedCrc):
      return stream[0 ..< candidateLen]
  raise newException(ZippyError, "cannot join DEFLATE block with either marker")

proc joinBlocks*(blocks: openArray[string]): string =
  ## Concatenate independently compressed blocks into one DEFLATE stream.
  result = ""
  for part in blocks:
    result.add part
