## Unit tests for the DOM-free XML tokenizer and span-based DOM.

import std/[random, strutils]
import ../../src/xlsx/xmlio/tokenizer
import ../../src/xlsx/xmlio/spandom

proc tokenize(data: string, chunkSize: int): seq[string] =
  var tokenizer = newXmlTokenizer()
  var pos = 0
  while pos < data.len:
    let count = min(chunkSize, data.len - pos)
    tokenizer.addChunk(data.toOpenArrayByte(pos, pos + count - 1),
                       final = pos + count == data.len)
    pos += count
  while true:
    let token = tokenizer.next()
    case token.kind
    of xtEof:
      break
    of xtNeedMore:
      raise newException(XlsxXmlFormatError, "tokenizer needs more data")
    of xtText, xtCData, xtComment, xtPi:
      result.add $token.kind & ":" & token.text.sliceString
    else:
      result.add $token.kind & ":" & token.localName.sliceString

proc assertSameAcrossChunks(data, expected: string) =
  for chunk in [1, 7, 13, 4096, max(1, data.len)]:
    doAssert tokenize(data, chunk).join("|") == expected,
      "chunk size " & $chunk & " produced different events"

proc testEntities() =
  let data = "<r>a&amp;b&lt;c&gt;d&quot;e&apos;&#65;&#x42;&#x1F600;_x0043_</r>"
  let events = tokenize(data, 3)
  doAssert events == @[
    "xtStart:r",
    "xtText:a&b<c>d\"e'AB\xF0\x9F\x98\x80C",
    "xtEnd:r"
  ], events.join("|")
  assertSameAcrossChunks(data, events.join("|"))

proc testLineEndingNormalization() =
  # XML 1.0 turns literal CRLF and lone CR into LF; numeric character
  # references are not normalized. CDATA follows the same end-of-line rule.
  let data = "<r a=\"x\r\ny\">a\r\nb\rc&#13;d<![CDATA[e\r\nf]]></r>"
  let events = tokenize(data, 3)
  doAssert events == @[
    "xtStart:r",
    "xtText:a\nb\nc\rd",
    "xtCData:e\nf",
    "xtEnd:r"
  ], events.join("|")
  assertSameAcrossChunks(data, events.join("|"))

  var tokenizer = newXmlTokenizer()
  tokenizer.addChunk("<r a=\"x\r\ny\"/>", final = true)
  doAssert tokenizer.next().attrs[0].value.sliceString == "x\ny"

proc testSurrogatePair() =
  let data = "<r>_xD83D__xDE00_</r>"
  let events = tokenize(data, 2)
  doAssert events == @["xtStart:r", "xtText:\xF0\x9F\x98\x80", "xtEnd:r"],
    events.join("|")
  assertSameAcrossChunks(data, events.join("|"))

proc testNamespacesAndStrict() =
  let transitional = "<x:row xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><c/></x:row>"
  let strict = "<row xmlns=\"http://purl.oclc.org/ooxml/spreadsheetml/main\"><c/></row>"
  for data in [transitional, strict]:
    let events = tokenize(data, 5)
    doAssert events == @["xtStart:row", "xtStart:c", "xtEnd:c", "xtEnd:row"],
      events.join("|")
    assertSameAcrossChunks(data, events.join("|"))

  var tokenizer = newXmlTokenizer()
  tokenizer.addChunk(strict, final = true)
  discard tokenizer.next()
  doAssert tokenizer.next().isStrict

proc testBomAndEncoding() =
  let data = "\xef\xbb\xbf<r/>"
  doAssert tokenize(data, 2) == @["xtStart:r", "xtEnd:r"]
  for bom in ["\xff\xfe", "\xfe\xff", "\xff\xfe\x00\x00", "\x00\x00\xfe\xff"]:
    var tokenizer = newXmlTokenizer()
    tokenizer.addChunk(bom & "<r/>", final = true)
    doAssertRaises(XlsxXmlFormatError):
      discard tokenizer.next()

proc testSkipNodes() =
  let data = "<?xml version=\"1.0\"?><!-- c --><![CDATA[<raw>]]><r a='1' b=\"2\"/>"
  let events = tokenize(data, 4)
  doAssert events == @[
    "xtPi:xml version=\"1.0\"",
    "xtComment: c ",
    "xtCData:<raw>",
    "xtStart:r",
    "xtEnd:r"
  ], events.join("|")
  assertSameAcrossChunks(data, events.join("|"))

proc testLargeChunkBoundaries() =
  # Regression: a '<' or '</' at the very end of a 64 KiB chunk must ask for
  # more input instead of being reported as an invalid XML name.
  let startBoundary = "<r>" & repeat('a', 65532) & "<c/></r>"
  doAssert tokenize(startBoundary, 64 * 1024) == @[
    "xtStart:r",
    "xtText:" & repeat('a', 65532),
    "xtStart:c",
    "xtEnd:c",
    "xtEnd:r"
  ]

  let endBoundary = "<r>" & repeat('a', 65531) & "</r>"
  doAssert tokenize(endBoundary, 64 * 1024) == @[
    "xtStart:r",
    "xtText:" & repeat('a', 65531),
    "xtEnd:r"
  ]

  let attrBoundary = "<r " & repeat('a', 65532) & "=\"1\"/>"
  doAssert tokenize(attrBoundary, 64 * 1024) == @["xtStart:r", "xtEnd:r"]

proc testAbsoluteOffsets() =
  # Span indexes must survive BOM stripping, every chunk boundary and buffer
  # compaction. Regression: skipping the BOM again after `pos` returned to zero
  # used to consume the first three bytes of the next tag.
  let data = "\xEF\xBB\xBF<root>" & repeat("<item>value</item>", 20_000) &
    "</root>"
  for chunkSize in [1, 7, 4096, 65_536]:
    var tokenizer = newXmlTokenizer()
    var
      starts: seq[int] = @[]
      texts: seq[int] = @[]
      pos = 0
    while pos < data.len:
      let count = min(chunkSize, data.len - pos)
      tokenizer.addChunk(data.toOpenArrayByte(pos, pos + count - 1),
                         final = pos + count == data.len)
      pos += count
      while true:
        let token = tokenizer.next()
        case token.kind
        of xtNeedMore, xtEof:
          break
        of xtStart:
          if token.localName.sliceString == "item":
            starts.add tokenizer.tagStartOffset(token.name)
        of xtText:
          if token.text.sliceString == "value":
            texts.add tokenizer.sliceAbsoluteOffset(token.text)
        else:
          discard

    doAssert starts.len == 20_000, "chunk size " & $chunkSize
    doAssert texts.len == 20_000, "chunk size " & $chunkSize
    var search = 0
    for i, start in starts:
      let expected = data.find("<item>", search)
      doAssert start == expected, "chunk " & $chunkSize & ", item " & $i &
        ": expected " & $expected & ", got " & $start
      doAssert texts[i] == start + 6, "chunk " & $chunkSize & ", text " & $i &
        " has a wrong absolute offset"
      search = expected + 1

proc testRejectsDtdAndLimits() =
  var tokenizer = newXmlTokenizer()
  tokenizer.addChunk("<!DOCTYPE r [<!ENTITY x \"y\">]><r/>", final = true)
  doAssertRaises(XlsxXmlFormatError):
    discard tokenizer.next()

  tokenizer = newXmlTokenizer(XlsxXmlLimits(maxDepth: 2))
  tokenizer.addChunk("<a><b><c/></b></a>", final = true)
  doAssertRaises(XlsxXmlLimitError):
    while tokenizer.next().kind != xtEof:
      discard

  tokenizer = newXmlTokenizer(XlsxXmlLimits(maxEntities: 1))
  tokenizer.addChunk("<r>&amp;&amp;</r>", final = true)
  doAssertRaises(XlsxXmlLimitError):
    while tokenizer.next().kind != xtEof:
      discard

proc fuzzTokenizer() =
  # Deterministic mutation fuzzing: malformed input may raise XlsxXmlError, but
  # it must never crash, loop forever or exceed the configured buffer limit.
  var rng = initRand(20261127)
  let base = "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>1 &amp; 2</v></c></row>"
  for _ in 0 ..< 2000:
    var data = base
    for _ in 0 .. rng.rand(3):
      if data.len == 0:
        break
      let at = rng.rand(data.len - 1)
      case rng.rand(2)
      of 0:
        data[at] = char(rng.rand(255))
      of 1:
        data.insert($char(rng.rand(255)), at)
      else:
        data = data[0 ..< at] & data[at + 1 .. ^1]
    var tokenizer = newXmlTokenizer(XlsxXmlLimits(maxBuffer: 1_000_000))
    var pos = 0
    while pos < data.len:
      let count = min(7, data.len - pos)
      tokenizer.addChunk(data.toOpenArrayByte(pos, pos + count - 1),
                         final = pos + count == data.len)
      pos += count
    var guard = 0
    while true:
      let kind =
        try:
          tokenizer.next().kind
        except XlsxXmlError:
          break
      if kind == xtEof:
        break
      doAssert kind != xtNeedMore, "final input returned xtNeedMore"
      inc guard
      doAssert guard < 10000, "tokenizer did not terminate"

proc testSpandomRawPreservation() =
  let source = "<?xml version=\"1.0\"?>\n<workbook>\n  <sheets>\n    <sheet name=\"A\" sheetId=\"1\"/>\n  </sheets>\n</workbook>\n"
  var doc = parseSpandom(source)
  doAssert doc.serialize() == source
  let sheet = doc.root.findChild("sheets").findChild("sheet")
  doAssert sheet.attrValue("name") == "A"
  doAssert sheet.attrValue("sheetId") == "1"
  sheet.setAttr("name", "B")
  let saved = doc.serialize()
  doAssert saved.contains("<sheet name=\"B\" sheetId=\"1\"/>")
  doAssert saved.contains("<?xml version=\"1.0\"?>\n<workbook>\n  <sheets>\n")
  doAssert saved.contains("\n  </sheets>\n</workbook>\n")
  doAssert saved.replace("<sheet name=\"B\" sheetId=\"1\"/>",
                         "<sheet name=\"A\" sheetId=\"1\"/>") == source

proc testSpandomTextAndChildren() =
  var doc = parseSpandom("<r><a>one</a><b>two</b></r>")
  doc.root.findChild("a").setText("1 & 2")
  doAssert doc.serialize() == "<r><a>1 &amp; 2</a><b>two</b></r>"
  doc.root.addChild(newSpandomElement("c"))
  doAssert doc.serialize() == "<r><a>1 &amp; 2</a><b>two</b><c/></r>"

proc testMultipleDecodedAttributes() =
  # Regression: decoded attribute values must not share the tokenizer's
  # temporary decode buffer, otherwise the last value overwrites the rest.
  var tokenizer = newXmlTokenizer()
  tokenizer.addChunk("<r a=\"A &amp; B\" b=\"C &lt; D\" c=\"plain\"/>", final = true)
  let token = tokenizer.next()
  doAssert token.attrs.len == 3
  doAssert token.attrs[0].value.sliceString == "A & B"
  doAssert token.attrs[1].value.sliceString == "C < D"
  doAssert token.attrs[2].value.sliceString == "plain"

testEntities()
testMultipleDecodedAttributes()
testLineEndingNormalization()
testSurrogatePair()
testNamespacesAndStrict()
testBomAndEncoding()
testSkipNodes()
testLargeChunkBoundaries()
testAbsoluteOffsets()
testRejectsDtdAndLimits()
fuzzTokenizer()
testSpandomRawPreservation()
testSpandomTextAndChildren()
block skipElementBody:
  proc collectAfterSkip(xml: string, chunkSize: int): seq[string] =
    var tokenizer = newXmlTokenizer()
    var pos = 0
    var finalSent = false
    while true:
      if pos < xml.len:
        let e = min(pos + chunkSize, xml.len)
        let isFinal = e == xml.len
        tokenizer.addChunk(xml.toOpenArrayByte(pos, e - 1), final = isFinal)
        finalSent = isFinal
        pos = e
      elif not finalSent:
        tokenizer.addChunk([], final = true)
        finalSent = true
      let tok = tokenizer.next()
      case tok.kind
      of xtNeedMore: continue
      of xtEof: break
      of xtStart:
        let name = tok.localName.sliceString
        result.add "S:" & name
        if name == "sheetData" and not tok.selfClosing:
          var depth = 1
          while not tokenizer.skipElementBody("sheetData", depth):
            if pos < xml.len:
              let e = min(pos + chunkSize, xml.len)
              let isFinal = e == xml.len
              tokenizer.addChunk(xml.toOpenArrayByte(pos, e - 1), final = isFinal)
              finalSent = isFinal
              pos = e
            elif not finalSent:
              tokenizer.addChunk([], final = true)
              finalSent = true
            else:
              doAssert false, "skipElementBody needs more data after final"
          result.add "SKIPPED"
      of xtEnd:
        result.add "E:" & tok.localName.sliceString
      else:
        discard

  let base = """<?xml version="1.0"?><worksheet><sheetPr/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><mergeCells count="1"/><pageMargins/></worksheet>"""
  let expected = @["S:worksheet","S:sheetPr","E:sheetPr","S:sheetData","SKIPPED","S:mergeCells","E:mergeCells","S:pageMargins","E:pageMargins","E:worksheet"]
  for cs in [1,2,3,4,5,7,8,15,16,31,64,1024]:
    doAssert collectAfterSkip(base, cs) == expected, "chunk=" & $cs

  # namespaced tags, nested same-name, comments/CDATA/PI and quoted '>' inside attrs
  let tricky = """<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData><x:row><x:c r="A1" t="inlineStr"><x:is><x:t>a&gt;b</x:t></x:is></x:c></row><x:sheetData attr=">"><![CDATA[</sheetData>]]><!-- </sheetData> --><?pi </sheetData>?><x:row/></x:sheetData></x:row></x:sheetData><x:mergeCells/></x:worksheet>"""
  let trickyExpected = @["S:worksheet","S:sheetData","SKIPPED","S:mergeCells","E:mergeCells","E:worksheet"]
  for cs in [1,2,3,7,17,64,256]:
    doAssert collectAfterSkip(tricky, cs) == trickyExpected, "tricky chunk=" & $cs

  # self-closing sheetData
  let selfClosing = """<worksheet><sheetData/><mergeCells/></worksheet>"""
  for cs in [1,3,8,64]:
    doAssert collectAfterSkip(selfClosing, cs) == @["S:worksheet","S:sheetData","E:sheetData","S:mergeCells","E:mergeCells","E:worksheet"]

echo "txmlio: all tokenizer and spandom tests passed"
