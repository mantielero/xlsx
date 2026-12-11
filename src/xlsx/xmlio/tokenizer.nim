#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## DOM-free pull tokenizer for the XML parts on the critical path.
##
## Events point into the input buffer as `(pointer, length)` slices; no string
## is allocated per event. Entity decoding runs only when a slice actually
## contains `&` or an OOXML `_xHHHH_` escape, and writes into a reusable scratch
## buffer. Slices are valid until the next call to `next` or `addChunk`.
##
## Input is UTF-8. A UTF-8 BOM is skipped; UTF-16 and UTF-32 BOMs raise
## `XlsxXmlFormatError`. Prefixes are resolved once at the root element and
## compared by local name, so `x:row` and `row` behave identically. Both
## Transitional and Strict OOXML namespace URIs are accepted.

import std/[strutils, tables]

runnableExamples:
  var reader = newXmlTokenizer()
  reader.addChunk("<row><c r=\"A1\">&amp;</c></row>", final = true)
  var depth = 0
  while true:
    let token = reader.next()
    case token.kind
    of xtEof: break
    of xtStart: inc depth
    of xtEnd: dec depth
    else: discard
  doAssert depth == 0

type
  XlsxXmlError* = object of CatchableError
    ## Base error for malformed XML input.

  XlsxXmlFormatError* = object of XlsxXmlError
    ## The input is not well-formed or uses an unsupported encoding.

  XlsxXmlLimitError* = object of XlsxXmlError
    ## A configured tokenizer limit was exceeded.

  XlsxXmlLimits* = object
    ## Conservative resource limits for untrusted XML.
    maxDepth*: int = 256
    maxAttributes*: int = 1024
    maxAttributeLen*: int = 65536
    maxEntities*: int = 100000
    maxBuffer*: int = 64 * 1024 * 1024

  XlsxSlice* = object
    ## Borrowed bytes; valid until the tokenizer is advanced again.
    data*: ptr UncheckedArray[byte]
    len*: int

  XlsxXmlAttr* = object
    name*: XlsxSlice
      ## Qualified attribute name, e.g. `r:id`.
    localName*: XlsxSlice
      ## Name without its prefix.
    value*: XlsxSlice
      ## Decoded value.
    ownedValue: string
      ## Stable storage when decoding needed a private buffer.

  XlsxXmlTokenKind* = enum
    xtStart
    xtEnd
    xtText
    xtCData
    xtComment
    xtPi
    xtNeedMore
    xtEof

  XlsxXmlToken* = object
    kind*: XlsxXmlTokenKind
    name*: XlsxSlice
    localName*: XlsxSlice
    prefix*: XlsxSlice
    attrs*: seq[XlsxXmlAttr]
    text*: XlsxSlice
    selfClosing*: bool
    syntheticEnd*: bool
      ## True for the generated `xtEnd` of a self-closing start tag.
    isStrict*: bool

  XlsxXmlTokenizer* = ref object
    buffer: string
    pos: int
    baseOffset: int
      ## Bytes removed from the front of `buffer` by BOM stripping or `compact`.
    validated: bool
    final: bool
    limits: XlsxXmlLimits
    decoded: string
    namespaces: Table[string, string]
    strict: bool
    depth: int
    entityCount: int
    pendingEnd: XlsxSlice
    hasPendingEnd: bool
    compactThreshold: int

proc defaultXmlLimits*(): XlsxXmlLimits {.inline.} = XlsxXmlLimits()

proc failXml(message: string) {.noreturn.} =
  raise newException(XlsxXmlFormatError, message)

proc failLimit(message: string) {.noreturn.} =
  raise newException(XlsxXmlLimitError, message)

proc newXmlTokenizer*(limits = defaultXmlLimits()): XlsxXmlTokenizer =
  ## Create an empty tokenizer. Feed it with `addChunk`.
  result = XlsxXmlTokenizer(limits: limits, compactThreshold: 64 * 1024)

proc position*(t: XlsxXmlTokenizer): int {.inline.} =
  ## Offset just after the last event consumed.
  t.pos

proc sliceOffset*(t: XlsxXmlTokenizer, slice: XlsxSlice): int =
  ## Offset of `slice` inside the tokenizer buffer, for span-based DOMs.
  if slice.len == 0 or t.buffer.len == 0:
    return 0
  int(cast[uint](slice.data) - cast[uint](t.buffer[0].addr))

proc absolutePosition*(t: XlsxXmlTokenizer): int =
  ## Offset just after the last consumed event in the complete input stream.
  t.baseOffset + t.pos

proc sliceAbsoluteOffset*(t: XlsxXmlTokenizer, slice: XlsxSlice): int =
  ## Offset of `slice` in the complete input stream, across chunk compaction.
  t.baseOffset + t.sliceOffset(slice)

proc tagStartOffset*(t: XlsxXmlTokenizer, slice: XlsxSlice): int =
  ## Absolute offset of the `<` that opens the tag whose name is `slice`.
  ## `slice` must come from a token name, not from decoded text.
  if slice.len == 0 or t.buffer.len == 0:
    failXml("cannot locate an empty tag name")
  var offset = t.sliceOffset(slice) - 1
  while offset >= 0 and t.buffer[offset] != '<':
    dec offset
  if offset < 0:
    failXml("tag name has no opening bracket")
  t.baseOffset + offset

proc sliceString*(slice: XlsxSlice): string =
  ## Copy a slice into a `string` for logging or value conversion.
  result = newString(slice.len)
  if slice.len > 0:
    copyMem(result[0].addr, slice.data, slice.len)

proc sliceAt(buffer: string, start, length: int): XlsxSlice =
  XlsxSlice(data: cast[ptr UncheckedArray[byte]](buffer[start].addr), len: length)

proc byteAt(t: XlsxXmlTokenizer, index: int): byte =
  byte(t.buffer[index])

proc startsWithAt(t: XlsxXmlTokenizer, index: int, value: string): bool =
  if index + value.len > t.buffer.len:
    return false
  for i, c in value:
    if t.buffer[index + i] != c:
      return false
  true

proc isSpace(b: byte): bool {.inline.} =
  b == 0x20 or b == 0x09 or b == 0x0a or b == 0x0d

proc isNameStart(b: byte): bool {.inline.} =
  (b >= byte('A') and b <= byte('Z')) or (b >= byte('a') and b <= byte('z')) or b == byte('_') or b == byte(':') or b >= 0x80

proc isNameChar(b: byte): bool {.inline.} =
  isNameStart(b) or (b >= byte('0') and b <= byte('9')) or b == byte('.') or b == byte('-')

proc splitName(slice: XlsxSlice): tuple[prefix, local: XlsxSlice] =
  for i in 0 ..< slice.len:
    if slice.data[i] == byte(':'):
      result.prefix = XlsxSlice(data: slice.data, len: i)
      result.local = XlsxSlice(data: cast[ptr UncheckedArray[byte]](slice.data[i + 1].addr), len: slice.len - i - 1)
      return
  result.local = slice

proc sliceEquals*(slice: XlsxSlice, value: string): bool {.inline.} =
  if slice.len != value.len:
    return false
  for i in 0 ..< value.len:
    if slice.data[i] != byte(value[i]):
      return false
  true

proc addDecoded(t: XlsxXmlTokenizer, b: byte) =
  t.decoded.add char(b)

proc appendCodepoint(t: XlsxXmlTokenizer, value: uint32) =
  if value > 0x10ffff'u32:
    failXml("character reference is out of range")
  if value >= 0xd800'u32 and value <= 0xdfff'u32:
    failXml("unpaired UTF-16 surrogate in character reference")
  if value > 0xffff'u32:
    addDecoded t, byte(0xf0 or (value shr 18))
    addDecoded t, byte(0x80 or ((value shr 12) and 0x3f))
    addDecoded t, byte(0x80 or ((value shr 6) and 0x3f))
    addDecoded t, byte(0x80 or (value and 0x3f))
  elif value > 0x7ff'u32:
    addDecoded t, byte(0xe0 or (value shr 12))
    addDecoded t, byte(0x80 or ((value shr 6) and 0x3f))
    addDecoded t, byte(0x80 or (value and 0x3f))
  elif value > 0x7f'u32:
    addDecoded t, byte(0xc0 or (value shr 6))
    addDecoded t, byte(0x80 or (value and 0x3f))
  else:
    addDecoded t, byte(value)

proc decodeHex(t: XlsxXmlTokenizer, slice: XlsxSlice, start: int, hex: bool): int =
  var value = 0'u32
  var i = start
  while i < slice.len:
    let b = slice.data[i]
    let digit =
      if b >= byte('0') and b <= byte('9'): b - byte('0')
      elif hex and b >= byte('a') and b <= byte('f'): b - byte('a') + 10'u8
      elif hex and b >= byte('A') and b <= byte('F'): b - byte('A') + 10'u8
      else: break
    value = value * (if hex: 16'u32 else: 10'u32) + uint32(digit)
    inc i
  if i == start:
    failXml("empty numeric character reference")
  t.appendCodepoint(value)
  result = i

proc ooxmlEscape(slice: XlsxSlice, at: int): tuple[ok: bool, value: uint32, next: int] =
  ## Parse `_xHHHH_` at `at`, without allocating a string.
  result = (false, 0, at)
  if at + 6 >= slice.len or slice.data[at] != byte('_') or
     slice.data[at + 1] != byte('x') or slice.data[at + 6] != byte('_'):
    return
  var value = 0'u32
  for k in 0 ..< 4:
    let c = slice.data[at + 2 + k]
    let digit =
      if c >= byte('0') and c <= byte('9'): c - byte('0')
      elif c >= byte('a') and c <= byte('f'): c - byte('a') + 10'u8
      elif c >= byte('A') and c <= byte('F'): c - byte('A') + 10'u8
      else: return
    value = (value shl 4) or uint32(digit)
  result = (true, value, at + 7)

proc decodedSlice(t: XlsxXmlTokenizer): XlsxSlice =
  if t.decoded.len == 0:
    return XlsxSlice(len: 0)
  XlsxSlice(data: cast[ptr UncheckedArray[byte]](t.decoded[0].addr),
          len: t.decoded.len)

proc decodeSlice(t: XlsxXmlTokenizer, slice: XlsxSlice): XlsxSlice =
  ## Decode entities and `_xHHHH_` escapes only when they are present, and
  ## apply the XML 1.0 end-of-line rule to literal CR and CRLF. Character
  ## references such as `&#13;` are not end-of-line normalized.
  var hasEscape = false
  var hasEol = false
  for i in 0 ..< slice.len:
    let b = slice.data[i]
    if b == byte('\r'):
      hasEol = true
    if b == byte('&') or ooxmlEscape(slice, i).ok:
      hasEscape = true
    if hasEscape and hasEol:
      break
  if not hasEscape and not hasEol:
    return slice

  t.decoded.setLen(0)
  var i = 0
  while i < slice.len:
    let b = slice.data[i]
    if b == byte('\r'):
      addDecoded t, byte('\n')
      if i + 1 < slice.len and slice.data[i + 1] == byte('\n'):
        inc i
      inc i
    elif b == byte('&'):
      inc t.entityCount
      if t.entityCount > t.limits.maxEntities:
        failLimit("too many XML entities")
      var endPos = i + 1
      while endPos < slice.len and slice.data[endPos] != byte(';') and
            endPos - i < 16:
        inc endPos
      if endPos >= slice.len or slice.data[endPos] != byte(';'):
        failXml("unterminated XML entity")
      let name = XlsxSlice(data: cast[ptr UncheckedArray[byte]](slice.data[i + 1].addr),
                         len: endPos - i - 1)
      case sliceString(name)
      of "amp": addDecoded t, byte('&')
      of "lt": addDecoded t, byte('<')
      of "gt": addDecoded t, byte('>')
      of "quot": addDecoded t, byte('"')
      of "apos": addDecoded t, byte(39)
      else:
        if name.len > 1 and name.data[0] == byte('#'):
          let isHex = name.data[1] == byte('x') or name.data[1] == byte('X')
          let consumed = t.decodeHex(name, (if isHex: 2 else: 1), isHex)
          if consumed != name.len:
            failXml("invalid numeric character reference")
        else:
          failXml("unknown XML entity: &" & sliceString(name) & ";")
      i = endPos + 1
    else:
      let escape = ooxmlEscape(slice, i)
      if escape.ok:
        var codepoint = escape.value
        var next = escape.next
        # OOXML escapes UTF-16 code units; combine surrogate pairs when the
        # two escapes are adjacent, as Excel does for non-BMP characters.
        if codepoint >= 0xd800'u32 and codepoint <= 0xdbff'u32:
          let low = ooxmlEscape(slice, next)
          if low.ok and low.value >= 0xdc00'u32 and low.value <= 0xdfff'u32:
            codepoint = 0x10000'u32 +
              ((codepoint - 0xd800'u32) shl 10) + (low.value - 0xdc00'u32)
            next = low.next
        t.appendCodepoint(codepoint)
        i = next
      else:
        addDecoded t, b
        inc i
  result = t.decodedSlice()

proc normalizeEol(t: XlsxXmlTokenizer, slice: XlsxSlice): XlsxSlice =
  ## Apply the XML 1.0 end-of-line rule to raw slices used by CDATA nodes.
  for i in 0 ..< slice.len:
    if slice.data[i] != byte('\r'):
      continue
    t.decoded.setLen(0)
    var pos = 0
    while pos < slice.len:
      let b = slice.data[pos]
      if b == byte('\r'):
        addDecoded t, byte('\n')
        if pos + 1 < slice.len and slice.data[pos + 1] == byte('\n'):
          inc pos
      else:
        addDecoded t, b
      inc pos
    return t.decodedSlice()
  slice

proc compact(t: XlsxXmlTokenizer) =
  if t.pos == 0 or t.pos < t.compactThreshold:
    return
  inc t.baseOffset, t.pos
  t.buffer = t.buffer[t.pos .. ^1]
  t.pos = 0

proc addChunk*(t: XlsxXmlTokenizer, data: openArray[byte], final = false) =
  ## Append a chunk of XML bytes. Call with `final = true` at end of input.
  if t.final:
    failXml("cannot add data after the final chunk")
  if data.len > 0:
    if t.buffer.len + data.len > t.limits.maxBuffer:
      failLimit("XML input buffer exceeds the configured limit")
    t.compact()
    var chunk = newString(data.len)
    if data.len > 0:
      copyMem(chunk[0].addr, data[0].addr, data.len)
    t.buffer.add chunk
  t.final = final

proc addChunk*(t: XlsxXmlTokenizer, data: string, final = false) =
  ## Append a chunk of XML bytes from a string.
  if data.len == 0:
    t.addChunk([], final)
  else:
    t.addChunk(data.toOpenArrayByte(0, data.len - 1), final)

proc validateEncoding(t: XlsxXmlTokenizer) =
  if t.validated:
    return
  if t.buffer.len >= 4 and t.buffer[0] == '\x00' and t.buffer[1] == '\x00' and
     t.buffer[2] == '\xfe' and t.buffer[3] == '\xff':
    failXml("UTF-32BE XML is not supported; convert to UTF-8")
  if t.buffer.len >= 4 and t.buffer[0] == '\xff' and t.buffer[1] == '\xfe' and
     t.buffer[2] == '\x00' and t.buffer[3] == '\x00':
    failXml("UTF-32LE XML is not supported; convert to UTF-8")
  if t.buffer.len >= 2 and t.buffer[0] == '\xfe' and t.buffer[1] == '\xff':
    failXml("UTF-16BE XML is not supported; convert to UTF-8")
  if t.buffer.len >= 2 and t.buffer[0] == '\xff' and t.buffer[1] == '\xfe':
    failXml("UTF-16LE XML is not supported; convert to UTF-8")
  # Strip the UTF-8 BOM once instead of skipping three bytes on every `next`
  # call: a compaction can reset `pos` to zero in the middle of the document.
  if t.buffer.len >= 3 and t.buffer[0] == '\xef' and t.buffer[1] == '\xbb' and
     t.buffer[2] == '\xbf':
    t.buffer = t.buffer[3 .. ^1]
    inc t.baseOffset, 3
  if t.buffer.len >= 3 or t.final:
    t.validated = true

proc skipSpace(t: XlsxXmlTokenizer) =
  while t.pos < t.buffer.len and isSpace(t.byteAt(t.pos)):
    inc t.pos

proc parseName(t: XlsxXmlTokenizer, start: int): int =
  if start >= t.buffer.len:
    if t.final:
      failXml("expected an XML name at position " & $start)
    raise newException(XlsxXmlLimitError, "incomplete XML name")
  if not isNameStart(t.byteAt(start)):
    failXml("expected an XML name at position " & $start)
  var pos = start
  while pos < t.buffer.len and isNameChar(t.byteAt(pos)):
    inc pos
  if pos == t.buffer.len and not t.final:
    raise newException(XlsxXmlLimitError, "incomplete XML name")
  result = pos

proc cMemchr(s: pointer, c: cint, n: csize_t): pointer {.importc: "memchr", header: "<string.h>".}

proc findByte(t: XlsxXmlTokenizer, start: int, needle: byte): int =
  let remaining = t.buffer.len - start
  if remaining <= 0:
    return -1
  let found = cMemchr(t.buffer[start].addr, cint(needle), csize_t(remaining))
  if found == nil:
    -1
  else:
    cast[int](found) - cast[int](t.buffer[0].addr)

proc findSequence(t: XlsxXmlTokenizer, start: int, value: string): int =
  if value.len == 0: return start
  var pos = start
  let first = byte(value[0])
  while pos + value.len <= t.buffer.len:
    let hit = t.findByte(pos, first)
    if hit < 0 or hit + value.len > t.buffer.len:
      break
    if t.startsWithAt(hit, value):
      return hit
    pos = hit + 1
  if t.final:
    failXml("unterminated XML construct: " & value)
  -1

proc skipName(t: XlsxXmlTokenizer, start: int): int =
  ## Advance past an XML name. Returns -1 when incomplete and not final.
  if start >= t.buffer.len:
    if t.final:
      failXml("expected an XML name at position " & $start)
    return -1
  if not isNameStart(t.byteAt(start)):
    failXml("expected an XML name at position " & $start)
  var pos = start
  while pos < t.buffer.len and isNameChar(t.byteAt(pos)):
    inc pos
  if pos == t.buffer.len and not t.final:
    return -1
  result = pos

proc localNameMatchesAt(t: XlsxXmlTokenizer, nameStart, nameEnd: int, local: string): bool =
  var actualStart = nameStart
  var i = nameStart
  while i < nameEnd:
    if t.byteAt(i) == byte(':'):
      actualStart = i + 1
      break
    inc i
  let actualLen = nameEnd - actualStart
  if actualLen != local.len: return false
  for j in 0 ..< local.len:
    if t.byteAt(actualStart + j) != byte(local[j]):
      return false
  true

proc skipElementBody*(t: XlsxXmlTokenizer, localName: string, depth: var int): bool =
  ## Skip body content until the matching end tag of `localName` is consumed.
  ## Call after consuming a non-self-closing start token for `localName`.
  ## `depth` must start at 1. Returns true when the end tag was consumed.
  ## Returns false when more input is needed; caller must addChunk() and retry.
  ## On false, `t.pos` is rewound to the start of the incomplete markup so the
  ## next call resumes safely. No text/attribute decoding or token objects.
  while true:
    if t.pos >= t.buffer.len:
      if t.final:
        failXml("unterminated element: " & localName)
      return false
    if t.byteAt(t.pos) != byte('<'):
      let hit = t.findByte(t.pos, byte('<'))
      if hit < 0:
        t.pos = t.buffer.len
        if t.final:
          failXml("unterminated element: " & localName)
        return false
      t.pos = hit
      continue

    let markupStart = t.pos
    if t.pos + 1 >= t.buffer.len:
      if t.final: failXml("unterminated markup while skipping " & localName)
      t.pos = markupStart
      return false
    let b1 = t.byteAt(t.pos + 1)

    if b1 == byte('!'):
      # Distinguish comment / CDATA / declaration. Need enough for prefix.
      if t.startsWithAt(t.pos, "<!--"):
        let endPos = t.findSequence(t.pos + 4, "-->")
        if endPos < 0: t.pos = markupStart; return false
        t.pos = endPos + 3
        continue
      # CDATA prefix may be split across chunks.
      let cdataPrefix = "<![CDATA["
      var maybeCdata = true
      let avail = t.buffer.len - t.pos
      for k in 0 ..< min(avail, cdataPrefix.len):
        if t.byteAt(t.pos + k) != byte(cdataPrefix[k]):
          maybeCdata = false
          break
      if maybeCdata and avail < cdataPrefix.len:
        if t.final: failXml("unterminated CDATA while skipping " & localName)
        t.pos = markupStart
        return false
      if t.startsWithAt(t.pos, cdataPrefix):
        let endPos = t.findSequence(t.pos + 9, "]]>")
        if endPos < 0: t.pos = markupStart; return false
        t.pos = endPos + 3
        continue
      if t.startsWithAt(t.pos, "<!DOCTYPE") or t.startsWithAt(t.pos, "<!ENTITY"):
        failXml("DTD declarations are not allowed")
      let endPos = t.findSequence(t.pos + 2, ">")
      if endPos < 0: t.pos = markupStart; return false
      t.pos = endPos + 1
      continue

    if b1 == byte('?'):
      let endPos = t.findSequence(t.pos + 2, "?>")
      if endPos < 0: t.pos = markupStart; return false
      t.pos = endPos + 2
      continue

    if b1 == byte('/'):
      let nameStart = t.pos + 2
      let nameEnd = t.skipName(nameStart)
      if nameEnd < 0: t.pos = markupStart; return false
      var p = nameEnd
      while p < t.buffer.len and isSpace(t.byteAt(p)):
        inc p
      if p >= t.buffer.len:
        if t.final: failXml("unterminated end tag while skipping " & localName)
        t.pos = markupStart
        return false
      if t.byteAt(p) != byte('>'):
        failXml("unexpected characters in end tag while skipping " & localName)
      if t.localNameMatchesAt(nameStart, nameEnd, localName):
        dec depth
        if depth == 0:
          t.pos = p + 1
          dec t.depth
          return true
      t.pos = p + 1
      continue

    # Start tag
    let nameStart = t.pos + 1
    let nameEnd = t.skipName(nameStart)
    if nameEnd < 0: t.pos = markupStart; return false
    let same = t.localNameMatchesAt(nameStart, nameEnd, localName)
    var p = nameEnd
    var quote: byte = 0
    while true:
      if p >= t.buffer.len:
        if t.final: failXml("unterminated start tag while skipping " & localName)
        t.pos = markupStart
        return false
      let c = t.byteAt(p)
      if quote != 0:
        if c == quote:
          quote = 0
        inc p
        continue
      if c == byte('"') or c == byte(39):
        quote = c
        inc p
        continue
      if c == byte('>'):
        t.pos = p + 1
        if same:
          inc depth
        break
      if c == byte('/') and p + 1 < t.buffer.len and t.byteAt(p + 1) == byte('>'):
        t.pos = p + 2
        # self-closing same-name tag: no depth change
        break
      if c == byte('/') and p + 1 >= t.buffer.len:
        if t.final: failXml("unterminated start tag while skipping " & localName)
        t.pos = markupStart
        return false
      inc p

proc parseAttributes(t: XlsxXmlTokenizer, token: var XlsxXmlToken): bool =
  ## Parse attributes. Returns false when the input is incomplete.
  var pos = t.pos
  while true:
    skipSpace(t)
    if t.pos >= t.buffer.len:
      if t.final: failXml("unterminated start tag")
      return false
    if t.byteAt(t.pos) == byte('>'):
      inc t.pos
      return true
    if t.byteAt(t.pos) == byte('/'):
      if t.pos + 1 >= t.buffer.len:
        if t.final: failXml("unterminated self-closing tag")
        return false
      if t.byteAt(t.pos + 1) != byte('>'):
        failXml("expected '>' after '/'")
      token.selfClosing = true
      inc t.pos, 2
      return true

    let nameStart = t.pos
    let nameEnd =
      try:
        t.parseName(nameStart)
      except XlsxXmlLimitError:
        return false
    t.pos = nameEnd
    var nameSlice = sliceAt(t.buffer, nameStart, nameEnd - nameStart)
    skipSpace(t)
    if t.pos >= t.buffer.len:
      if t.final: failXml("unterminated attribute")
      return false
    if t.byteAt(t.pos) != byte('='):
      failXml("attribute without a value: " & sliceString(nameSlice))
    inc t.pos
    skipSpace(t)
    if t.pos >= t.buffer.len:
      if t.final: failXml("unterminated attribute value")
      return false
    let quote = t.byteAt(t.pos)
    if quote != byte('"') and quote != byte('\''):
      failXml("attribute value is not quoted")
    inc t.pos
    let valueStart = t.pos
    while t.pos < t.buffer.len and t.byteAt(t.pos) != quote:
      inc t.pos
    if t.pos >= t.buffer.len:
      if t.final: failXml("unterminated attribute value")
      return false
    let valueEnd = t.pos
    inc t.pos
    if valueEnd - valueStart > t.limits.maxAttributeLen:
      failLimit("attribute value exceeds the configured limit")
    if token.attrs.len >= t.limits.maxAttributes:
      failLimit("too many attributes on an element")

    var decoded = t.decodeSlice(sliceAt(t.buffer, valueStart, valueEnd - valueStart))
    var ownedValue = ""
    if t.decoded.len > 0 and decoded.data == t.decoded[0].addr:
      # The shared decode buffer is reused by the next attribute, so give this
      # value stable storage before another decode overwrites it.
      ownedValue = decoded.sliceString
      if ownedValue.len > 0:
        decoded = sliceAt(ownedValue, 0, ownedValue.len)
      else:
        decoded.data = nil
        decoded.len = 0
    let split = splitName(nameSlice)
    token.attrs.add XlsxXmlAttr(name: nameSlice, localName: split.local,
                              value: decoded, ownedValue: ownedValue)

    # Namespace declarations are rare; avoid allocating strings for every
    # attribute. Only record xmlns declarations (handled again at root by
    # registerNamespaces for strict detection, but keep here for completeness).
    if sliceEquals(split.local, "xmlns") and split.prefix.len == 0:
      t.namespaces[""] = sliceString(decoded)
    elif sliceEquals(split.prefix, "xmlns"):
      t.namespaces[sliceString(split.local)] = sliceString(decoded)
    pos = t.pos

proc registerNamespaces(t: XlsxXmlTokenizer, token: var XlsxXmlToken) =
  for attr in token.attrs:
    let key = sliceString(attr.name)
    if key == "xmlns":
      t.namespaces[""] = sliceString(attr.value)
    elif key.startsWith("xmlns:"):
      t.namespaces[key[6 .. ^1]] = sliceString(attr.value)
  for uri in t.namespaces.values:
    if uri.contains("purl.oclc.org/ooxml"):
      t.strict = true
  token.isStrict = t.strict

proc next*(t: XlsxXmlTokenizer): XlsxXmlToken =
  ## Return the next event. `xtNeedMore` means call `addChunk` and retry.
  result = XlsxXmlToken(kind: xtEof)
  t.validateEncoding()
  if t.hasPendingEnd:
    t.hasPendingEnd = false
    result = XlsxXmlToken(kind: xtEnd, name: t.pendingEnd,
                        localName: splitName(t.pendingEnd).local,
                        syntheticEnd: true)
    dec t.depth
    return

  let eventStart = t.pos
  if t.pos >= t.buffer.len:
    if t.final: return
    t.pos = eventStart
    result.kind = xtNeedMore
    return

  if t.byteAt(t.pos) != byte('<'):
    let textStart = t.pos
    while t.pos < t.buffer.len and t.byteAt(t.pos) != byte('<'):
      inc t.pos
    if t.pos == t.buffer.len and not t.final:
      t.pos = eventStart
      result.kind = xtNeedMore
      return
    result = XlsxXmlToken(kind: xtText,
      text: t.decodeSlice(sliceAt(t.buffer, textStart, t.pos - textStart)))
    return

  if t.startsWithAt(t.pos, "<!--"):
    let endPos = t.findSequence(t.pos + 4, "-->")
    if endPos < 0:
      t.pos = eventStart
      result.kind = xtNeedMore
      return
    result = XlsxXmlToken(kind: xtComment,
      text: sliceAt(t.buffer, t.pos + 4, endPos - t.pos - 4))
    t.pos = endPos + 3
    return

  if t.startsWithAt(t.pos, "<![CDATA["):
    let endPos = t.findSequence(t.pos + 9, "]]>")
    if endPos < 0:
      t.pos = eventStart
      result.kind = xtNeedMore
      return
    result = XlsxXmlToken(kind: xtCData,
      text: t.normalizeEol(sliceAt(t.buffer, t.pos + 9, endPos - t.pos - 9)))
    t.pos = endPos + 3
    return

  if t.startsWithAt(t.pos, "<?"):
    let endPos = t.findSequence(t.pos + 2, "?>")
    if endPos < 0:
      t.pos = eventStart
      result.kind = xtNeedMore
      return
    result = XlsxXmlToken(kind: xtPi,
      text: sliceAt(t.buffer, t.pos + 2, endPos - t.pos - 2))
    t.pos = endPos + 2
    return

  if t.startsWithAt(t.pos, "<!DOCTYPE") or t.startsWithAt(t.pos, "<!ENTITY"):
    failXml("DTD declarations are not allowed")
  if t.startsWithAt(t.pos, "<!"):
    let endPos = t.findSequence(t.pos + 2, ">")
    if endPos < 0:
      t.pos = eventStart
      result.kind = xtNeedMore
      return
    t.pos = endPos + 1
    return t.next()

  if t.startsWithAt(t.pos, "</"):
    inc t.pos, 2
    let nameStart = t.pos
    var nameEnd: int
    try:
      nameEnd = t.parseName(nameStart)
    except XlsxXmlLimitError:
      t.pos = eventStart
      result.kind = xtNeedMore
      return
    if nameEnd == t.buffer.len and not t.final:
      t.pos = eventStart
      result.kind = xtNeedMore
      return
    let name = sliceAt(t.buffer, nameStart, nameEnd - nameStart)
    t.pos = nameEnd
    skipSpace(t)
    if t.pos >= t.buffer.len:
      if t.final: failXml("unterminated end tag")
      t.pos = eventStart
      result.kind = xtNeedMore
      return
    if t.byteAt(t.pos) != byte('>'):
      failXml("unexpected characters in end tag")
    inc t.pos
    dec t.depth
    if t.depth < 0:
      failXml("unbalanced closing tag")
    result = XlsxXmlToken(kind: xtEnd, name: name, localName: splitName(name).local,
                        isStrict: t.strict)
    return

  inc t.pos
  let nameStart = t.pos
  var nameEnd: int
  try:
    nameEnd = t.parseName(nameStart)
  except XlsxXmlLimitError:
    t.pos = eventStart
    result.kind = xtNeedMore
    return
  if nameEnd == t.buffer.len and not t.final:
    t.pos = eventStart
    result.kind = xtNeedMore
    return
  let name = sliceAt(t.buffer, nameStart, nameEnd - nameStart)
  t.pos = nameEnd
  result = XlsxXmlToken(kind: xtStart, name: name, isStrict: t.strict)
  let split = splitName(name)
  result.prefix = split.prefix
  result.localName = split.local
  if not t.parseAttributes(result):
    t.pos = eventStart
    result.kind = xtNeedMore
    return
  if t.depth == 0:
    t.registerNamespaces(result)
  inc t.depth
  if t.depth > t.limits.maxDepth:
    failLimit("XML nesting depth exceeds the configured limit")
  if result.selfClosing:
    t.pendingEnd = name
    t.hasPendingEnd = true
