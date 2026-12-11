#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Span-based DOM for small, editable XML parts.
##
## Each node records the byte range it occupied in the original document.
## `serialize` copies unchanged subtrees verbatim and only re-serializes nodes
## that were modified through `setAttr`, `setText` or `addChild`. This keeps
## formatting, prefixes and unknown elements byte-identical on a save.

import std/strutils
import ./tokenizer
export tokenizer

runnableExamples:
  import std/strutils
  var doc = parseSpandom("<workbook><sheets><sheet name=\"A\"/></sheets></workbook>")
  let sheets = doc.root.findChild("sheets")
  let sheet = sheets.findChild("sheet")
  doAssert sheet.attrValue("name") == "A"
  sheet.setAttr("name", "B")
  doAssert "<sheet name=\"B\"/>" in doc.serialize()

type
  XlsxSpandomNode* = ref object
    name*: string
    localName*: string
    attrs*: seq[XlsxXmlAttrValue]
    children*: seq[XlsxSpandomNode]
    text*: string
    rawStart*: int
    rawEnd*: int
    selfClosing*: bool
    dirty*: bool

  XlsxXmlAttrValue* = object
    name*: string
    localName*: string
    value*: string

  XlsxXmlSpanDom* = ref object
    source: string
    rootNode: XlsxSpandomNode
    prefix: string
    suffix: string

proc escapeXml(value: string): string =
  result = ""
  for c in value:
    case c
    of '&': result.add "&amp;"
    of '<': result.add "&lt;"
    of '>': result.add "&gt;"
    of '"': result.add "&quot;"
    of '\'': result.add "&apos;"
    else: result.add c

proc parseSpandom*(source: string): XlsxXmlSpanDom =
  ## Parse a small XML document into a span-based DOM.
  result = XlsxXmlSpanDom(source: source)
  var tokenizer = newXmlTokenizer()
  tokenizer.addChunk(source, final = true)
  var stack: seq[XlsxSpandomNode]
  var rootFound = false
  while true:
    let token = tokenizer.next()
    case token.kind
    of xtEof:
      break
    of xtNeedMore:
      raise newException(XlsxXmlFormatError, "incomplete XML document")
    of xtStart:
      var node = XlsxSpandomNode(
        name: token.name.sliceString,
        localName: token.localName.sliceString,
        rawStart: tokenizer.sliceOffset(token.name) - 1,
        selfClosing: token.selfClosing
      )
      for attr in token.attrs:
        node.attrs.add XlsxXmlAttrValue(
          name: attr.name.sliceString,
          localName: attr.localName.sliceString,
          value: attr.value.sliceString
        )
      if stack.len > 0:
        stack[^1].children.add node
      else:
        if rootFound:
          raise newException(XlsxXmlFormatError, "multiple root elements")
        result.rootNode = node
        rootFound = true
      if not token.selfClosing:
        stack.add node
      node.rawEnd = tokenizer.position()
    of xtEnd:
      if not token.syntheticEnd and stack.len > 0:
        let node = stack.pop()
        node.rawEnd = tokenizer.position()
    of xtText, xtCData:
      let node = XlsxSpandomNode(text: token.text.sliceString)
      if stack.len > 0:
        stack[^1].children.add node
    else:
      discard
  if not rootFound:
    raise newException(XlsxXmlFormatError, "XML document has no root element")
  if result.rootNode.rawStart > 0:
    result.prefix = source[0 ..< result.rootNode.rawStart]
  if result.rootNode.rawEnd >= 0 and result.rootNode.rawEnd < source.len:
    result.suffix = source[result.rootNode.rawEnd .. ^1]

proc newSpandomElement*(name: string): XlsxSpandomNode =
  ## Create a detached element with no attributes or children.
  let colon = name.find(':')
  XlsxSpandomNode(
    name: name,
    localName: (if colon >= 0: name[colon + 1 .. ^1] else: name),
    rawStart: -1,
    dirty: true
  )

proc root*(doc: XlsxXmlSpanDom): XlsxSpandomNode {.inline.} =
  ## The document element.
  doc.rootNode

proc findChild*(node: XlsxSpandomNode, localName: string): XlsxSpandomNode =
  ## First child element with the given local name, or nil.
  for child in node.children:
    if child.name.len > 0 and child.localName == localName:
      return child
  nil

proc children*(node: XlsxSpandomNode): seq[XlsxSpandomNode] {.inline.} =
  node.children

proc attrValue*(node: XlsxSpandomNode, name: string): string =
  ## Attribute value by qualified or local name; empty string when absent.
  for attr in node.attrs:
    if attr.name == name or attr.localName == name:
      return attr.value
  ""

proc setAttr*(node: XlsxSpandomNode, name, value: string) =
  ## Set an attribute, marking the node dirty.
  for i in 0 ..< node.attrs.len:
    if node.attrs[i].name == name or node.attrs[i].localName == name:
      node.attrs[i].value = value
      node.dirty = true
      return
  let colon = name.find(':')
  node.attrs.add XlsxXmlAttrValue(
    name: name,
    localName: (if colon >= 0: name[colon + 1 .. ^1] else: name),
    value: value
  )
  node.dirty = true

proc setText*(node: XlsxSpandomNode, value: string) =
  ## Replace all text children with a single text node.
  var kept: seq[XlsxSpandomNode]
  for child in node.children:
    if child.name.len > 0:
      kept.add child
  kept.add XlsxSpandomNode(text: value, dirty: true)
  node.children = kept
  node.dirty = true

proc addChild*(node: XlsxSpandomNode, child: XlsxSpandomNode) =
  ## Append a child element, marking the parent dirty.
  child.dirty = true
  node.children.add child
  node.dirty = true

proc modified(node: XlsxSpandomNode): bool =
  ## True when the node or any descendant needs re-serialization.
  if node.dirty:
    return true
  for child in node.children:
    if child.modified():
      return true
  false

proc serializeNode(doc: XlsxXmlSpanDom, node: XlsxSpandomNode, result: var string) =
  if not node.modified() and node.rawStart >= 0 and node.rawEnd > node.rawStart and
     node.rawEnd <= doc.source.len:
    result.add doc.source[node.rawStart ..< node.rawEnd]
    return
  if node.name.len == 0:
    if node.text.len > 0:
      result.add escapeXml(node.text)
    return
  result.add '<'
  result.add node.name
  for attr in node.attrs:
    result.add ' '
    result.add attr.name
    result.add "=\""
    result.add escapeXml(attr.value)
    result.add '"'
  if node.children.len == 0:
    result.add "/>"
    return
  result.add '>'
  for child in node.children:
    doc.serializeNode(child, result)
  result.add "</"
  result.add node.name
  result.add '>'

proc serializeNode*(doc: XlsxXmlSpanDom, node: XlsxSpandomNode): string =
  ## Serialize one node, copying unmodified subtrees verbatim.
  ##
  ## The returned fragment can be inserted into another part, for example a
  ## `<dxf>` record moved between style sheets.
  doc.serializeNode(node, result)

proc serialize*(doc: XlsxXmlSpanDom): string =
  ## Serialize the document, copying unmodified subtrees verbatim.
  if doc.rootNode == nil:
    return ""
  result = doc.prefix
  doc.serializeNode(doc.rootNode, result)
  result.add doc.suffix
