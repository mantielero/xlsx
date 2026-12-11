#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Workbook and sheet handles for the editor.
##
## Opens an OPC package, resolves the worksheet parts through the workbook
## relationships, and loads a sheet's XML lazily on first access. Saving marks
## only the sheets that were actually edited as dirty, so OPC copies every other
## part byte for byte. This module is the narrow 2c wiring (open/load/edit-reload/
## save with dirty tracking); the ergonomic API is built on top of it in phase 3.

import std/[strutils, tables]
import ../opc
import ../writer/styles as writerStyles
import ./styletable
import ./styleappend
import ./sheetxml
import ../features/imagedims
import ../core/errors
import ./create
import ../formula/refs

export opc, sheetxml

type
  XlsxBookSheet* = ref object
    ## One worksheet of an opened workbook.
    name*: string
      ## Worksheet name from the workbook part.
    partName*: string
      ## OPC part name (`xl/worksheets/sheetN.xml`).
    rId*: string
      ## Relationship id from the workbook part.
    document*: XlsxSheetDocument
      ## Parsed frame and cell model (loaded lazily).
    loaded*: bool
      ## Whether `document` has been parsed.
    dirty*: bool
      ## Whether the cell model changed and the part must be rewritten.

  XlsxWorkbookDocument* = ref object
    ## An opened OOXML package with its worksheets.
    pkg*: XlsxOpcPackage
      ## The underlying OPC package (owns part bytes and relationships).
    path*: string
      ## Source path.
    sheets*: seq[XlsxBookSheet]
      ## Worksheets in workbook order.
    styleTable*: XlsxStyleTable
      ## Style registry for created workbooks (`nil` when not editable/created).
    created*: bool
      ## True when this document came from `newWorkbook` (styles are serialized).
    tableCount*: int
      ## Number of `tableN.xml` parts assigned so far in this document.
    commentCount*: int
      ## Number of comment parts assigned so far in this document.
    drawingCount*: int
      ## Number of drawing parts assigned so far in this document.
    mediaCount*: int
      ## Number of media parts assigned so far in this document.
    properties*: DocProperties
      ## Core/extended/custom document properties; written when `touched`.
    workbookProtection*: WorkbookProtection
      ## Workbook protection; written into `xl/workbook.xml` when set.
    protectWorkbook*: bool
      ## Whether `workbookProtection` should be written.
    styleDateCache*: seq[bool]
      ## Lazily computed: whether each `cellXfs` index is a date format.

proc findTag(xml, local: string, startAt: int): int =
  ## Offset of the next `<[prefix:]local` opening tag at or after `startAt`, or -1.
  var i = startAt
  while true:
    let lt = xml.find('<', i)
    if lt < 0: return -1
    var j = lt + 1
    while j < xml.len and (xml[j] in {'a'..'z', 'A'..'Z', '_', ':'}):
      inc j
    let name = xml[lt + 1 ..< j]
    let localName = if ':' in name: name[name.rfind(':') + 1 .. ^1] else: name
    if localName == local:
      return lt
    i = lt + 1

proc sheetPartNames(pkg: XlsxOpcPackage): seq[tuple[name, rid: string]] =
  ## Worksheet `(name, r:id)` pairs in workbook order.
  ##
  ## Reads `<sheets>` from `xl/workbook.xml`, matching `<sheet>` regardless of
  ## the namespace prefix. The name is the `name` attribute and the rid the
  ## `r:id`; the part is resolved through the relationships.
  let workbook = pkg.readPart("xl/workbook.xml")
  var i = 0
  while true:
    let p = workbook.findTag("sheet", i)
    if p < 0:
      break
    let close = workbook.find('>', p)
    if close < 0:
      break
    let tag = workbook[p .. close]
    var name = ""
    var rid = ""
    let namePos = tag.find("name=\"")
    if namePos >= 0:
      let start = namePos + "name=\"".len
      let stop = tag.find('"', start)
      if stop > start:
        name = tag[start ..< stop]
    let ridPos = tag.find(":id=\"")
    if ridPos >= 0:
      let start = ridPos + ":id=\"".len
      let stop = tag.find('"', start)
      if stop > start:
        rid = tag[start ..< stop]
    result.add (name, rid)
    i = close + 1

proc openWorkbookDocument*(path: string, password = ""): XlsxWorkbookDocument =
  ## Open `path` and index its worksheets (no sheet XML is parsed yet).
  result = XlsxWorkbookDocument(pkg: openPackage(path, password = password),
                              path: path)
  for (name, rid) in result.pkg.sheetPartNames():
    var target = ""
    for rel in result.pkg.relationships("xl/workbook.xml"):
      if rel.id == rid:
        target = rel.target
        break
    if target.len == 0:
      continue
    result.sheets.add XlsxBookSheet(name: name, partName: target, rId: rid)
  # Seed the style table from the file's styles.xml so new records append.
  if result.pkg.hasPart("xl/styles.xml"):
    result.styleTable = newStyleTableFromXml(result.pkg.readPart("xl/styles.xml"))

proc close*(book: XlsxWorkbookDocument) =
  ## Release the underlying package.
  if book.pkg != nil:
    book.pkg.close()
    book.pkg = nil

proc ensureLoaded*(sheet: XlsxBookSheet, pkg: XlsxOpcPackage) =
  ## Parse the sheet's XML on first access.
  if sheet.loaded:
    return
  sheet.document = parseSheetXml(pkg.readPart(sheet.partName))
  sheet.loaded = true

proc sheetXml*(sheet: XlsxBookSheet): string =
  ## Serialize the sheet's current document.
  serialize(sheet.document)

proc markEdited*(sheet: XlsxBookSheet) =
  ## Record that the sheet was changed and must be rewritten on save.
  sheet.dirty = true

proc materializeImages(book: XlsxWorkbookDocument, sheet: XlsxBookSheet) =
  ## Write media + drawing parts for a sheet's images and add the `<drawing>`
  ## relationship.
  const rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  const drawingCt = "application/vnd.openxmlformats-officedocument.drawing+xml"
  var anchors: seq[(XlsxImageSpec, tuple[w, h: int64])]
  var relPairs: seq[(string, string)]
  for image in sheet.document.images.mitems:
    let ext = imageExtension(image.data)
    book.mediaCount = book.mediaCount + 1
    image.mediaPart = "xl/media/image" & $book.mediaCount & "." & ext
    discard book.pkg.addPart(image.mediaPart, imageContentType(ext), image.data)
    image.mediaRelId = "rId" & $(anchors.len + 1)
    var size = imageSize(image.data)
    let extent = imageExtent(image.width, image.height, size.width, size.height)
    anchors.add (image, extent)
    relPairs.add (image.mediaPart, image.mediaRelId)
  book.drawingCount = book.drawingCount + 1
  let n = book.drawingCount
  let drawingPart = "xl/drawings/drawing" & $n & ".xml"
  discard book.pkg.addPart(drawingPart, drawingCt, imageDrawingXml(anchors))
  discard book.pkg.addPart("xl/drawings/_rels/drawing" & $n & ".xml.rels",
    "application/vnd.openxmlformats-package.relationships+xml",
    imageDrawingRelsXml(relPairs))
  sheet.document.drawingRId = book.pkg.addRelationship(sheet.partName,
    rels & "/drawing", "../drawings/drawing" & $n & ".xml")

proc maxSheetPart(book: XlsxWorkbookDocument): int =
  ## Highest `sheetN.xml` number already used.
  for sheet in book.sheets:
    let name = sheet.partName
    let marker = "sheet"
    let slash = name.rfind('/')
    let stem = if slash >= 0: name[slash + 1 .. ^1] else: name
    if stem.startsWith(marker) and stem.endsWith(".xml"):
      let digits = stem[marker.len ..< stem.len - 4]
      try:
        result = max(result, parseInt(digits))
      except ValueError:
        discard

proc maxSheetId(book: XlsxWorkbookDocument): int =
  ## Highest `sheetId` used in `xl/workbook.xml`.
  let wb = book.pkg.readPart("xl/workbook.xml")
  var i = 0
  while true:
    let p = wb.find("<sheet ", i)
    if p < 0: break
    let close = wb.find('>', p)
    if close < 0: break
    let tag = wb[p .. close]
    let at = tag.find("sheetId=\"")
    if at >= 0:
      let start = at + "sheetId=\"".len
      let stop = tag.find('"', start)
      if stop > start:
        try: result = max(result, parseInt(tag[start ..< stop]))
        except ValueError: discard
    i = close + 1

proc addSheetDocument*(book: XlsxWorkbookDocument, name: string): XlsxBookSheet =
  ## Add a new empty worksheet to an opened or created workbook.
  ##
  ## Creates `xl/worksheets/sheetN.xml`, a workbook relationship, the content
  ## type override and a `<sheet>` entry in `xl/workbook.xml`. The sheet is
  ## serialized on the next save like any edited sheet.
  for sheet in book.sheets:
    if sheet.name.toLowerAscii == name.toLowerAscii:
      raise newException(XlsxError, "duplicate sheet name: " & name)
  let n = book.maxSheetPart + 1
  let partName = "xl/worksheets/sheet" & $n & ".xml"
  discard book.pkg.addPart(partName,
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
    emptySheetXml())
  let rid = book.pkg.addRelationship("xl/workbook.xml",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
    "worksheets/sheet" & $n & ".xml")
  let sheetId = book.maxSheetId + 1
  let wb = book.pkg.readPart("xl/workbook.xml")
  let close = wb.find("</sheets>")
  if close < 0:
    raise newException(XlsxError, "xl/workbook.xml has no </sheets>")
  let entry = "<sheet name=\"" & name & "\" sheetId=\"" & $sheetId &
    "\" r:id=\"" & rid & "\"/>"
  book.pkg.markDirty("xl/workbook.xml",
    wb[0 ..< close] & entry & wb[close .. ^1])
  result = XlsxBookSheet(name: name, partName: partName, rId: rid,
                       loaded: true,
                       document: parseSheetXml(emptySheetXml()), dirty: true)
  book.sheets.add result

proc copySheetDocument*(book: XlsxWorkbookDocument, source: XlsxBookSheet,
                        name: string): XlsxBookSheet =
  ## Add a worksheet that copies `source`'s cells, merges and layout, but not
  ## its drawings, comments or tables (matching the historical `copy`).
  for sheet in book.sheets:
    if sheet.name.toLowerAscii == name.toLowerAscii:
      raise newException(XlsxError, "duplicate sheet name: " & name)
  let n = book.maxSheetPart + 1
  let partName = "xl/worksheets/sheet" & $n & ".xml"
  # Build a clean document with only the cell model and layout.
  var doc = parseSheetXml(emptySheetXml())
  for row, col, cell in source.document.model.allCells:
    doc.model.setCell(row, col, cell)
  doc.merges = source.document.merges
  doc.columnWidths = source.document.columnWidths
  doc.rowOptions = source.document.rowOptions
  doc.freezeRows = source.document.freezeRows
  doc.freezeCols = source.document.freezeCols
  discard book.pkg.addPart(partName,
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
    emptySheetXml())
  let rid = book.pkg.addRelationship("xl/workbook.xml",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
    "worksheets/sheet" & $n & ".xml")
  let sheetId = book.maxSheetId + 1
  let wb = book.pkg.readPart("xl/workbook.xml")
  let close = wb.find("</sheets>")
  if close < 0:
    raise newException(XlsxError, "xl/workbook.xml has no </sheets>")
  let entry = "<sheet name=\"" & name & "\" sheetId=\"" & $sheetId &
    "\" r:id=\"" & rid & "\"/>"
  book.pkg.markDirty("xl/workbook.xml",
    wb[0 ..< close] & entry & wb[close .. ^1])
  result = XlsxBookSheet(name: name, partName: partName, rId: rid,
                       loaded: true, document: doc, dirty: true)
  book.sheets.add result

proc rewritePartRefs(pkg: XlsxOpcPackage, partName: string, edit: XlsxRefEdit) =
  ## Rewrite `ref="..."` attributes in an arbitrary part (tables, drawings).
  if not pkg.hasPart(partName): return
  let text = pkg.readPart(partName)
  var rewritten = newStringOfCap(text.len)
  var i = 0
  const needle = " ref=\""
  while i < text.len:
    let p = text.find(needle, i)
    if p < 0:
      rewritten.add text[i .. ^1]
      break
    rewritten.add text[i ..< p + needle.len]
    let start = p + needle.len
    let stop = text.find('"', start)
    if stop < 0:
      rewritten.add text[start .. ^1]
      break
    rewritten.add rewriteReference(text[start ..< stop], edit)
    rewritten.add '"'
    i = stop + 1
  if rewritten != text:
    pkg.markDirty(partName, rewritten)

proc shiftDrawingAnchors(pkg: XlsxOpcPackage, partName: string, edit: XlsxRefEdit) =
  ## Shift the 0-based `<xdr:col>`/`<xdr:row>` anchors in a drawing part.
  if not pkg.hasPart(partName): return
  proc shiftValue(value: string, at, count: int): string =
    try:
      var n = parseInt(value)
      if n >= at:
        if edit.operation == xroInsert: n += count
        elif n >= at + count: n -= count
        else: n = at
      $n
    except ValueError:
      value
  let text = pkg.readPart(partName)
  var pass1 = text
  if edit.axis == xraCol:
    var outCol = ""
    var j = 0
    while true:
      let p = pass1.find("<xdr:col>", j)
      if p < 0: outCol.add pass1[j .. ^1]; break
      outCol.add pass1[j ..< p + "<xdr:col>".len]
      let close = pass1.find("</xdr:col>", p)
      if close < 0: outCol.add pass1[p + "<xdr:col>".len .. ^1]; break
      outCol.add shiftValue(pass1[p + "<xdr:col>".len ..< close], edit.at, edit.count)
      outCol.add "</xdr:col>"
      j = close + "</xdr:col>".len
    pass1 = outCol
  elif edit.axis == xraRow:
    var outRow = ""
    var j = 0
    while true:
      let p = pass1.find("<xdr:row>", j)
      if p < 0: outRow.add pass1[j .. ^1]; break
      outRow.add pass1[j ..< p + "<xdr:row>".len]
      let close = pass1.find("</xdr:row>", p)
      if close < 0: outRow.add pass1[p + "<xdr:row>".len .. ^1]; break
      outRow.add shiftValue(pass1[p + "<xdr:row>".len ..< close], edit.at, edit.count)
      outRow.add "</xdr:row>"
      j = close + "</xdr:row>".len
    pass1 = outRow
  if pass1 != text:
    pkg.markDirty(partName, pass1)

proc shiftDefinedNames(book: XlsxWorkbookDocument, sheet: XlsxBookSheet) =
  ## Rewrite `<definedName>` bodies that reference the edited sheet's ranges.
  if sheet.document.suffixEdits.len == 0: return
  const part = "xl/workbook.xml"
  if not book.pkg.hasPart(part): return
  var text = book.pkg.readPart(part)
  let qualifier = "!" # only bodies with "SheetName!" are touched below
  discard qualifier
  for edit in sheet.document.suffixEdits:
    var rewritten = newStringOfCap(text.len)
    var i = 0
    while true:
      let open = text.find("<definedName", i)
      if open < 0:
        rewritten.add text[i .. ^1]
        break
      let gt = text.find('>', open)
      if gt < 0:
        rewritten.add text[i .. ^1]
        break
      let close = text.find("</definedName>", gt)
      if close < 0:
        rewritten.add text[i .. ^1]
        break
      let body = text[gt + 1 ..< close]
      rewritten.add text[i .. gt + 1]
      if body.contains(sheet.name & "!"):
        rewritten.add rewriteReference(body, edit)
      else:
        rewritten.add body
      rewritten.add "</definedName>"
      i = close + "</definedName>".len
    text = rewritten
  book.pkg.markDirty(part, text)

proc shiftRelatedParts(book: XlsxWorkbookDocument, sheet: XlsxBookSheet) =
  ## Rewrite `ref` ranges in the tables and drawings a sheet references after a
  ## structural edit (their parts live outside the worksheet).
  if sheet.document.suffixEdits.len == 0: return
  const relBase = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  for rel in book.pkg.relationships(sheet.partName):
    if rel.mode == tmExternal: continue
    if rel.kind == relBase & "/table":
      for edit in sheet.document.suffixEdits:
        book.pkg.rewritePartRefs(rel.target, edit)
    elif rel.kind == relBase & "/drawing":
      for edit in sheet.document.suffixEdits:
        book.pkg.rewritePartRefs(rel.target, edit)
        book.pkg.shiftDrawingAnchors(rel.target, edit)

proc saveWorkbookDocument*(book: XlsxWorkbookDocument, path = "") =
  ## Save the package, rewriting only edited sheets.
  ##
  ## When `path` is empty the workbook is saved back to `book.path` (atomically,
  ## through a temporary file). Sheets marked edited are serialized and marked
  ## dirty in the OPC layer; everything else is copied byte for byte.
  const tableRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table"
  const tableContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"
  for sheet in book.sheets:
    if sheet.dirty:
      # Materialize any tables: write tableN.xml parts and add the sheet
      # relationship so `<tableParts r:id>` resolves.
      if sheet.document.images.len > 0 and sheet.document.drawingRId.len == 0:
        book.materializeImages(sheet)
      if sheet.document.comments.len > 0 and sheet.document.legacyRId.len == 0:
        let n = book.commentCount + 1
        book.commentCount = n
        const rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        const commentsCt = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"
        const vmlCt = "application/vnd.openxmlformats-officedocument.vmlDrawing"
        discard book.pkg.addPart("xl/comments" & $n & ".xml", commentsCt,
                                 commentsXml(sheet.document.comments))
        discard book.pkg.addPart("xl/drawings/vmlDrawing" & $n & ".vml", vmlCt,
                                 vmlDrawingXml(sheet.document.comments))
        discard book.pkg.addRelationship(sheet.partName, rels & "/comments",
          "../comments" & $n & ".xml")
        sheet.document.legacyRId = book.pkg.addRelationship(sheet.partName,
          rels & "/vmlDrawing", "../drawings/vmlDrawing" & $n & ".vml")
      for table in sheet.document.tables.mitems:
        if table.partName.len == 0:
          let n = book.tableCount + 1
          book.tableCount = n
          table.partName = "xl/tables/table" & $n & ".xml"
          let slash = sheet.partName.rfind('/')
          let rel = "../tables/table" & $n & ".xml"
          table.relationshipId = book.pkg.addRelationship(
            sheet.partName, tableRel, rel)
          discard book.pkg.addPart(table.partName, tableContentType,
                                   tableXml(table, n))
      book.shiftRelatedParts(sheet)
      book.shiftDefinedNames(sheet)
      book.pkg.markDirty(sheet.partName, serialize(sheet.document))
  # Created workbooks serialize their style table from scratch; opened files
  # append only the editor's new records into the original part.
  if book.styleTable != nil:
    if book.created:
      book.pkg.markDirty("xl/styles.xml",
        writerStyles.serialize(book.styleTable.registry))
    elif book.pkg.hasPart("xl/styles.xml"):
      if book.styleTable.registry.addedXfCount > 0 or
         book.styleTable.registry.addedFontCount > 0 or
         book.styleTable.registry.addedFillCount > 0 or
         book.styleTable.registry.addedBorderCount > 0 or
         book.styleTable.registry.addedNumFmtCount > 0:
        book.pkg.markDirty("xl/styles.xml",
          spliceStylesXml(book.pkg.readPart("xl/styles.xml"),
                          book.styleTable.registry))
  # A file with a VBA project must use the macro-enabled workbook main type.
  if book.pkg.hasPart("xl/vbaProject.bin"):
    let ct = book.pkg.contentTypeOf("xl/workbook.xml")
    if ct.contains("spreadsheetml.sheet.main+xml") or
       ct.contains("spreadsheetml.template.main+xml"):
      let upgraded = if ct.contains("template"):
        "application/vnd.ms-excel.template.macroEnabled.main+xml"
      else:
        "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
      book.pkg.setContentType("xl/workbook.xml", upgraded)
  if book.protectWorkbook:
    let wbXml = book.pkg.readPart("xl/workbook.xml")
    if not wbXml.contains("<workbookProtection"):
      let frag = workbookProtectionXml(book.workbookProtection)
      let at = wbXml.find("<sheets")
      if at >= 0:
        book.pkg.markDirty("xl/workbook.xml",
          wbXml[0 ..< at] & frag & wbXml[at .. ^1])
  if book.properties.touched:
    const coreCt = "application/vnd.openxmlformats-package.core-properties+xml"
    const appCt = "application/vnd.openxmlformats-officedocument.extended-properties+xml"
    let core = corePropertiesXml(book.properties)
    let app = appPropertiesXml(book.properties)
    if book.pkg.hasPart("docProps/core.xml"):
      # Preserve unknown core fields (language, revision, ...) when editing.
      book.pkg.markDirty("docProps/core.xml",
        mergeCoreProperties(book.pkg.readPart("docProps/core.xml"),
                            book.properties))
    else:
      discard book.pkg.addPart("docProps/core.xml", coreCt, core)
      discard book.pkg.addRelationship("",
        "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
        "docProps/core.xml")
    if book.pkg.hasPart("docProps/app.xml"):
      book.pkg.markDirty("docProps/app.xml", app)
    else:
      discard book.pkg.addPart("docProps/app.xml", appCt, app)
      discard book.pkg.addRelationship("",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
        "docProps/app.xml")
    let custom = customPropertiesXml(book.properties)
    if custom.len > 0:
      discard book.pkg.addPart("docProps/custom.xml",
        "application/vnd.openxmlformats-officedocument.custom-properties+xml",
        custom)
      discard book.pkg.addRelationship("", 
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties",
        "docProps/custom.xml")
  let target = if path.len > 0: path else: book.path
  book.pkg.save(target)
  book.path = target
  for sheet in book.sheets:
    sheet.dirty = false

proc dateFormatCode(code: string): bool =
  ## Heuristic: does a number-format code represent a date/time?
  var i = 0
  var quoted = false
  while i < code.len:
    let c = code[i]
    if c == '"': quoted = not quoted; inc i; continue
    if quoted: inc i; continue
    if c == '\\': inc i, 2; continue
    if c == '[':
      let close = code.find(']', i)
      if close < 0: break
      if close > i + 1 and code[i + 1] in {'h', 'H', 'm', 'M', 's', 'S'}:
        return true
      i = close + 1
      continue
    if c in {'d', 'D', 'y', 'Y', 'h', 'H', 's', 'S', 'm', 'M'}:
      return true
    inc i
  false

proc styleIsDate*(book: XlsxWorkbookDocument, styleIndex: int): bool =
  ## Whether `styleIndex` (a `cellXfs` index) uses a date number format.
  if book.pkg == nil or not book.pkg.hasPart("xl/styles.xml"):
    return false
  if book.styleDateCache.len == 0:
    let xml = book.pkg.readPart("xl/styles.xml")
    # Custom number formats by id.
    var custom: Table[int, string]
    var i = 0
    while true:
      let p = xml.find("<numFmt ", i)
      if p < 0: break
      let gt = xml.find('>', p)
      if gt < 0: break
      let tag = xml[p .. gt]
      let idAt = tag.find("numFmtId=\"")
      let codeAt = tag.find("formatCode=\"")
      if idAt >= 0 and codeAt >= 0:
        let idStart = idAt + "numFmtId=\"".len
        let idStop = tag.find('"', idStart)
        let cStart = codeAt + "formatCode=\"".len
        let cStop = tag.find('"', cStart)
        if idStop > idStart and cStop > cStart:
          try: custom[parseInt(tag[idStart ..< idStop])] = tag[cStart ..< cStop]
          except ValueError: discard
      i = gt + 1
    # cellXfs numFmtIds in order.
    let cx = xml.find("<cellXfs")
    if cx >= 0:
      let cxEnd = xml.find("</cellXfs>", cx)
      let xfSpan = if cxEnd > cx: xml[cx ..< cxEnd] else: ""
      var j = 0
      while true:
        let p = xfSpan.find("<xf ", j)
        if p < 0: break
        let gt = xfSpan.find('>', p)
        if gt < 0: break
        let tag = xfSpan[p .. gt]
        var id = 0
        let at = tag.find("numFmtId=\"")
        if at >= 0:
          let start = at + "numFmtId=\"".len
          let stop = tag.find('"', start)
          if stop > start:
            try: id = parseInt(tag[start ..< stop]) except ValueError: discard
        book.styleDateCache.add(
          (id >= 14 and id <= 22) or (id >= 45 and id <= 47) or
          (custom.hasKey(id) and dateFormatCode(custom[id])))
        j = gt + 1
  if styleIndex >= 0 and styleIndex < book.styleDateCache.len:
    book.styleDateCache[styleIndex]
  else:
    false
