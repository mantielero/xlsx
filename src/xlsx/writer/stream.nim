#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Constant-memory worksheet writer.
##
## Rows are written in ascending order directly into a streamed ZIP entry; the
## worksheet is never held in memory as a complete string. Text cells use
## inline strings by default. The shared-strings mode appends each `<si>` to a
## temporary file and copies it into `xl/sharedStrings.xml` on close, so both
## modes keep memory bounded by one row plus a small output buffer.
## `writeSheetElement` places worksheet-level elements in ECMA-376 sequence
## order: elements before `sheetData` must be supplied before the first row,
## and elements after it are buffered and flushed on close. Numeric cells use
## shortest round-trip float formatting and an exact integer path; integers
## above 2^53 can be stored as strings when the option is enabled. An optional
## `XlsxWriteOptions.stylesDocument` lets a new package reuse an existing
## workbook's styles, named styles, differential formats and theme. Streamed
## parts are deflated in independent blocks compressed by a worker pool, which
## keeps output small without buffering a whole worksheet; stored output is
## available by setting `compression` to false. `setTables`, `setComments` and
## `setImages` emit small table, note and drawing parts with shared worksheet
## relationship ids, VML shapes and content types in constant memory.
## `setProperties` writes core, extended and custom document properties on close.
## `setSparklines` writes x14 sparkline groups into the worksheet extension
## list, merging with a raw list supplied by `setWorksheetExtensions`.
##
## The writer creates a new workbook. Modifying an existing workbook stays in
## the legacy save path, which preserves parts that are not understood.

import std/[options, os, strutils, syncio, times]
import ../reader/stream as readerTypes
import ../features/imagedims
import ../formula/future
import ../richtext
import ../styles as styleDocument
import ../zipwriter
import ./styles
import ./limits
import ./numbers
export limits
export numbers

runnableExamples:
  import std/os
  let path = getTempDir() / "xl-streaming-example.xlsx"
  var writer = openStreamingWriter(path)
  writer.freezePanes(rows = 1)
  writer.setDimension("A1:B1")
  writer.writeSheetElement(sekMergeCells,
    "<mergeCells count=\"1\"><mergeCell ref=\"A1:B1\"/></mergeCells>")
  writer.writeRow(1, @[textCell("hello"), numberCell(42)])
  writer.close()
  doAssert fileExists(path)
  removeFile(path)

const
  MainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  RelationshipsNamespace =
    "http://schemas.openxmlformats.org/package/2006/relationships"
  ContentTypesNamespace =
    "http://schemas.openxmlformats.org/package/2006/content-types"
  DocumentRelationships =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  CorePropertiesRelationship =
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
  ExtendedPropertiesRelationship =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties"
  CustomPropertiesRelationship = DocumentRelationships & "/custom-properties"
  MimeXml = "application/xml"
  MimeRelationships = "application/vnd.openxmlformats-package.relationships+xml"
  MimeSheetMain =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
  MimeWorksheet =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
  MimeStyles =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"
  MimeSharedStrings =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"
  MimeTheme =
    "application/vnd.openxmlformats-officedocument.theme+xml"
  MimeTable =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"
  MimeComments =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"
  MimeVml =
    "application/vnd.openxmlformats-officedocument.vmlDrawing"
  MimeDrawing =
    "application/vnd.openxmlformats-officedocument.drawing+xml"
  MimeChart =
    "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
  MimeMetadata =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"
  ChartNamespace =
    "http://schemas.openxmlformats.org/drawingml/2006/chart"
  DrawingNamespace =
    "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
  DrawingMlNamespace =
    "http://schemas.openxmlformats.org/drawingml/2006/main"
  EmuPerPixel = 9525
    ## EMU units in one image pixel at 96 DPI.
  DefaultColumnEmu = 609_600
    ## Fallback width of one Excel column when an anchor has no explicit offset.
  DefaultRowEmu = 190_500
    ## Fallback height of one Excel row when an anchor has no explicit offset.
  VmlNamespaceV = "urn:schemas-microsoft-com:vml"
  VmlNamespaceO = "urn:schemas-microsoft-com:office:office"
  VmlNamespaceX = "urn:schemas-microsoft-com:office:excel"
  MimeCoreProperties =
    "application/vnd.openxmlformats-package.core-properties+xml"
  MimeExtendedProperties =
    "application/vnd.openxmlformats-officedocument.extended-properties+xml"
  MimeCustomProperties =
    "application/vnd.openxmlformats-officedocument.custom-properties+xml"
  CoreNamespace =
    "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
  DublinCoreNamespace = "http://purl.org/dc/elements/1.1/"
  DublinTermsNamespace = "http://purl.org/dc/terms/"
  SchemaInstanceNamespace = "http://www.w3.org/2001/XMLSchema-instance"
  ExtendedPropertiesNamespace =
    "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
  CustomPropertiesNamespace =
    "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
  VtPropertiesNamespace =
    "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
  CustomPropertyFormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
  SparklineExtensionUri = "{05C60535-1F16-4FD2-B633-F4F36F0B64E0F}"
    ## OPC extension uri reserved by Excel for x14 sparkline groups.
  SparklineNamespace =
    "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
  SparklineDataNamespace = "http://schemas.microsoft.com/office/excel/2006/main"

type
  XlsxSheetElementKind* = enum
    ## Worksheet child elements in the order required by ECMA-376.
    ## The enum declaration itself is the single source of truth for the
    ## serializer: elements are emitted by ascending ordinal value.
    sekSheetPr
    sekDimension
    sekSheetViews
    sekSheetFormatPr
    sekCols
    sekSheetData
    sekSheetCalcPr
    sekSheetProtection
    sekProtectedRanges
    sekScenarios
    sekAutoFilter
    sekSortState
    sekDataConsolidate
    sekCustomSheetViews
    sekMergeCells
    sekPhoneticPr
    sekConditionalFormatting
    sekDataValidations
    sekHyperlinks
    sekPrintOptions
    sekPageMargins
    sekPageSetup
    sekHeaderFooter
    sekRowBreaks
    sekColBreaks
    sekCustomProperties
    sekCellWatches
    sekIgnoredErrors
    sekSmartTags
    sekDrawing
    sekLegacyDrawing
    sekLegacyDrawingHF
    sekDrawingHF
    sekPicture
    sekOleObjects
    sekControls
    sekWebPublishItems
    sekTableParts
    sekExtLst

  XlsxWriteStringMode* = enum
    ## How text cells are stored in the generated workbook.
    wsmInline
      ## Write `inlineStr` cells and no shared-strings part (constant memory).
    wsmSharedTemp
      ## Stage shared strings in a temporary file and stream the part on close.

  XlsxWriteOptions* = object
    ## Options for `openStreamingWriter`.
    stringMode*: XlsxWriteStringMode = wsmInline
      ## Storage strategy for text cells.
    chunkSize*: int = 64 * 1024
      ## Size of the buffer flushed into the ZIP entry after each group of rows.
    largeIntegersAsText*: bool = false
      ## Store integers whose magnitude exceeds 2^53 as strings, preserving
      ## digits that binary64 cannot represent.
    compression*: bool = true
      ## Deflate streamed parts in independent parallel blocks.
    compressionLevel*: int = DefaultDeflateLevel
      ## zippy compression level used for the streamed blocks.
    compressionBlockSize*: int = DefaultDeflateBlockSize
      ## Size of each independently compressed block.
    compressionThreads*: int = 0
      ## Worker count; non-positive values select up to eight processors.
    stylesDocument*: styleDocument.XlsxStylesDocument = nil
      ## Optional open style document to reuse. When set, `registerStyle`
      ## appends formats to this document and `close` writes its styles and
      ## theme parts; the caller must keep the document open until then.
    qualifyFutureFunctions*: bool = true
      ## Prefix Excel 2010+ and dynamic-array function names with `_xlfn.` /
      ## `_xlfn._xlws.` when writing formulas, so Excel does not show `#NAME?`.
      ## Already-prefixed names are left untouched.
    fullCalcOnLoad*: bool = true
      ## Emit `<calcPr calcId="124519" fullCalcOnLoad="1"/>` so Excel recalculates
      ## every formula when the workbook opens. The writer stores no cached
      ## results, so this keeps cells correct; set it to false to keep stored
      ## values as-is.

  XlsxWriteCellKind* = enum
    ## Value type of a cell passed to the streaming writer.
    wckNumber
    wckText
    wckRichText
      ## Text cell with per-run fonts.
    wckBoolean
    wckError
    wckEmpty
      ## Cell with no value, used for absent `Option` fields.

  XlsxWriteCell* = object
    ## One typed cell value, with an optional `cellXfs` style id and formula.
    kind*: XlsxWriteCellKind = wckNumber
    text*: string = ""
      ## Value for text and error cells, or the cached result of a text formula.
    number*: float = 0
      ## Value for float cells.
    hasInteger*: bool = false
      ## Whether this numeric cell carries an exact integer value.
    integer*: int64 = 0
      ## Exact value for integer cells created by `numberCell`.
    integerText*: string = ""
      ## Exact decimal value for unsigned integers above `high(int64)`.
    boolean*: bool = false
      ## Value for boolean cells.
    riches*: RichTexts = @[]
      ## Runs of a `wckRichText` cell; empty for other cell kinds.
    style*: int = 0
      ## Id returned by `XlsxFormatRegistry.registerFormat`; 0 is the default.
    formula*: string = ""
      ## Formula source without a leading `=`; empty when the cell has none.
    arrayFormula*: bool = false
      ## Write the formula as a legacy CSE array formula (`t="array"`).
    arrayRef*: string = ""
      ## Range the array formula fills, e.g. `A1:A3`. Required with
      ## `arrayFormula`; the formula is written on the top-left cell only.
    dynamicArray*: bool = false
      ## Write the formula as a dynamic-array formula: `t="array"` plus the
      ## `cm="1"` cell-metadata attribute and an `xl/metadata.xml` part, so
      ## Excel keeps the spilled range dynamic.

  XlsxWriteRowOptions* = object
    ## Presentation options for a written row.
    height*: float = 0
      ## Height in points; zero leaves the worksheet default.
    hidden*: bool = false
      ## Whether the row is hidden.
    outlineLevel*: int = -1
      ## Outline level from 0 to 7, or -1 when unspecified.
    collapsed*: bool = false
      ## Whether the outline group starting at this row is collapsed.

  XlsxSheetRelationship = object
    ## One worksheet relationship emitted on close.
    id*: string
    kind*: string
    target*: string

  XlsxStreamingWriter* = ref object
    ## Writer for a new workbook with one worksheet.
    zip: XlsxZipWriter
    sheet: XlsxZipStreamEntry
    deflatedSheet: XlsxZipDeflateEntry
    options: XlsxWriteOptions
    sheetName: string
    properties: readerTypes.XlsxDocumentProperties
    hasProperties: bool
    registry*: XlsxFormatRegistry
      ## Format registry; register styles before writing the cells that use them.
    buffer: string
    activeRow: int
    lastRow: int
    lastColumn: int
    stringCount: int
    stringFile: File
    stringPath: string
    sheetDataStarted: bool
    definedNames: seq[readerTypes.XlsxDefinedName]
      ## Defined names emitted in `xl/workbook.xml`, including built-in names.
    tables: seq[readerTypes.XlsxTable]
      ## Tables emitted as `xl/tables/tableN.xml` parts on close.
    comments: seq[readerTypes.XlsxComment]
      ## Legacy notes emitted as `xl/comments1.xml` and VML on close.
    images: seq[readerTypes.XlsxImage]
      ## Pictures emitted as `xl/drawings/drawing1.xml` and media on close.
    imageExtensions: seq[string]
      ## Media file extensions, parallel to `images`.
    imageMediaTypes: seq[string]
      ## Content types, parallel to `images`.
    charts: seq[readerTypes.XlsxChart]
      ## Charts emitted as `xl/charts/chartN.xml` and a drawing on close.
    workbookProtection: Option[readerTypes.XlsxStreamWorkbookProtection]
      ## Workbook protection emitted in `xl/workbook.xml`, when present.
    rawExtensions: string
      ## Raw worksheet `<extLst>` supplied by `setWorksheetExtensions`.
    hasRawExtensions: bool
      ## Whether `rawExtensions` was set, including an empty fragment.
    sparklines: seq[readerTypes.XlsxSparklineGroup]
      ## Sparkline groups emitted in the final worksheet extension list.
    rels: seq[XlsxSheetRelationship]
      ## Relationships from the worksheet to its added parts.
    relCount: int = 0
      ## Number of allocated relationship ids.
    hasDynamicArrays: bool
      ## Whether any cell was written as a dynamic-array formula.
    sheetElements: array[XlsxSheetElementKind, seq[string]]
    elementBytes: int
      ## Bounded size of the buffered worksheet elements around `sheetData`.
    closed: bool

const
  # Worksheet element local names in ECMA-376 schema order (§18.3.1),
  # stored as one newline-separated spec and split at load.
  SheetElementSpec = "sheetPr\ndimension\nsheetViews\nsheetFormatPr\ncols\nsheetData\nsheetCalcPr\nsheetProtection\nprotectedRanges\nscenarios\nautoFilter\nsortState\ndataConsolidate\ncustomSheetViews\nmergeCells\nphoneticPr\nconditionalFormatting\ndataValidations\nhyperlinks\nprintOptions\npageMargins\npageSetup\nheaderFooter\nrowBreaks\ncolBreaks\ncustomProperties\ncellWatches\nignoredErrors\nsmartTags\ndrawing\nlegacyDrawing\nlegacyDrawingHF\ndrawingHF\npicture\noleObjects\ncontrols\nwebPublishItems\ntableParts\nextLst"
  MaxSheetElementBytes = 16 * 1024 * 1024
    ## Upper bound of the elements buffered around `sheetData`.

let SheetElementNames = SheetElementSpec.split('\n')
  ## Worksheet element local names indexed by `XlsxSheetElementKind`.

proc defaultWriteOptions*(): XlsxWriteOptions {.inline.} =
  ## Inline strings, a 64 KiB chunk buffer and numeric large integers.
  XlsxWriteOptions()

proc failWrite(message: string) {.noreturn.} =
  raise newException(XlsxWriteError, message)

proc numberCell*(value: SomeNumber, style = 0, formula = ""): XlsxWriteCell =
  ## Construct a numeric cell; integers and floats are both accepted.
  ##
  ## Integer inputs keep their exact decimal value instead of being converted
  ## to binary64. Unsigned values above `high(int64)` are kept as decimal text.
  when value is SomeInteger:
    when value is SomeUnsignedInt:
      let unsigned = uint64(value)
      if unsigned > uint64(high(int64)):
        return XlsxWriteCell(kind: wckNumber, hasInteger: true,
                           integerText: $value, style: style, formula: formula)
    result = XlsxWriteCell(kind: wckNumber, hasInteger: true,
                         integer: int64(value), style: style, formula: formula)
  else:
    result = XlsxWriteCell(kind: wckNumber, number: value.float, style: style,
                         formula: formula)

proc textCell*(value: string, style = 0, formula = ""): XlsxWriteCell =
  ## Construct a text cell, stored according to the writer's string mode.
  result = XlsxWriteCell(kind: wckText, text: value, style: style,
                       formula: formula)

proc arrayFormulaCell*(value: SomeNumber, formula, arrayRef: string,
                       style = 0): XlsxWriteCell =
  ## Construct a legacy CSE array-formula cell (`t="array"`).
  ##
  ## `arrayRef` is the range the formula fills, for example `"A1:A3"`. Write the
  ## cell on the top-left position of `arrayRef`; the remaining cells of the
  ## range hold their cached values as ordinary cells. `value` is the cached
  ## result stored for the top-left cell.
  when value is SomeInteger:
    result = XlsxWriteCell(kind: wckNumber, hasInteger: true, integer: int64(value),
                         style: style, formula: formula, arrayFormula: true,
                         arrayRef: arrayRef)
  else:
    result = XlsxWriteCell(kind: wckNumber, number: value.float, style: style,
                         formula: formula, arrayFormula: true,
                         arrayRef: arrayRef)

proc textArrayFormulaCell*(value, formula, arrayRef: string,
                           style = 0): XlsxWriteCell =
  ## Construct a legacy CSE array-formula cell whose cached result is text.
  result = XlsxWriteCell(kind: wckText, text: value, style: style,
                       formula: formula, arrayFormula: true, arrayRef: arrayRef)

proc dynamicArrayCell*(value: SomeNumber, formula, arrayRef: string,
                       style = 0): XlsxWriteCell =
  ## Construct a dynamic-array formula cell (`t="array"` plus `cm="1"`).
  ##
  ## Write it on the top-left cell of `arrayRef`; Excel spills the result. The
  ## writer emits an `xl/metadata.xml` part and the `sheetMetadata` relationship
  ## so Excel treats the range as dynamic rather than a legacy CSE array.
  when value is SomeInteger:
    result = XlsxWriteCell(kind: wckNumber, hasInteger: true, integer: int64(value),
                         style: style, formula: formula, arrayFormula: true,
                         arrayRef: arrayRef, dynamicArray: true)
  else:
    result = XlsxWriteCell(kind: wckNumber, number: value.float, style: style,
                         formula: formula, arrayFormula: true,
                         arrayRef: arrayRef, dynamicArray: true)

proc textDynamicArrayCell*(value, formula, arrayRef: string,
                           style = 0): XlsxWriteCell =
  ## Construct a dynamic-array formula cell whose cached result is text.
  result = XlsxWriteCell(kind: wckText, text: value, style: style,
                       formula: formula, arrayFormula: true, arrayRef: arrayRef,
                       dynamicArray: true)

proc richTextCell*(runs: RichTexts, style = 0, formula = ""): XlsxWriteCell =
  ## Construct a string cell with one `<r>` per run, including its `<rPr>` fonts.
  ##
  ## `text` holds the concatenated run text and is used as the cached value of
  ## a formula cell. The writer stores the runs as `<is>` or `<si>` according
  ## to `XlsxWriteOptions.stringMode`.
  result = XlsxWriteCell(kind: wckRichText, text: richTextValue(runs),
                       riches: runs, style: style, formula: formula)

proc boolCell*(value: bool, style = 0): XlsxWriteCell =
  ## Construct a boolean cell.
  result = XlsxWriteCell(kind: wckBoolean, boolean: value, style: style)

proc errorCell*(value: string, style = 0): XlsxWriteCell =
  ## Construct an error cell, for example `#DIV/0!`.
  result = XlsxWriteCell(kind: wckError, text: value, style: style)

proc emptyCell*(style = 0): XlsxWriteCell =
  ## Construct a cell with no value. It is written as `<c r="..."/>`, optionally
  ## carrying a style, and is the representation used for absent `Option` fields.
  result = XlsxWriteCell(kind: wckEmpty, style: style)

proc columnName(column: int): string =
  ## Convert a one-based column index to its A1 letters.
  var value = column
  while value > 0:
    dec value
    result = chr(ord('A') + value mod 26) & result
    value = value div 26

proc addEscapedText(result: var string, value: string) =
  for c in value:
    case c
    of '&': result.add("&amp;")
    of '<': result.add("&lt;")
    of '>': result.add("&gt;")
    of '\n': result.add("&#10;")
    of '\r': result.add("&#13;")
    of '\t': result.add("&#9;")
    else:
      if byte(c) < 0x20:
        failWrite("control character " & $byte(c) & " cannot be written to XML")
      result.add(c)

proc addEscapedAttr(result: var string, value: string) =
  for c in value:
    case c
    of '&': result.add("&amp;")
    of '<': result.add("&lt;")
    of '>': result.add("&gt;")
    of '"': result.add("&quot;")
    else: result.add(c)

proc needsPreserve(value: string): bool =
  if value.len == 0:
    return false
  if value[0] in {' ', '\t', '\n', '\r'} or
     value[^1] in {' ', '\t', '\n', '\r'}:
    return true
  for c in value:
    if c in {'\n', '\r', '\t'}:
      return true
  false

proc uniqueTempPath(prefix: string): string =
  let stamp = $int(epochTime() * 1_000_000_000.0)
  for attempt in 0 .. 100:
    let candidate = getTempDir() / (prefix & "-" & $getCurrentProcessId() &
                                    "-" & stamp & "-" & $attempt & ".tmp")
    if not fileExists(candidate):
      return candidate
  failWrite("cannot allocate a temporary file for shared strings")

proc elementLocalName(xml: string): string =
  ## Return the local name of the first element in a trusted XML fragment.
  ## Declarations, closing tags and comments are rejected; a namespace prefix
  ## is stripped so callers may use either `x:mergeCells` or `mergeCells`.
  if xml.len < 3 or xml[0] != '<' or xml[1] in {'!', '?', '/'}:
    return ""
  var pos = 1
  while pos < xml.len and xml[pos] notIn {' ', '\t', '\r', '\n', '/', '>'}:
    inc pos
  let raw = xml[1 ..< pos]
  let colon = raw.find(':')
  if colon >= 0:
    result = raw[colon + 1 .. ^1]
  else:
    result = raw

proc validateExtensionXml(xml, owner: string) =
  ## Validate a caller-supplied raw `<extLst>` fragment for `owner`.
  if elementLocalName(xml) != "extLst":
    failWrite(owner & " extension must be an <extLst> fragment")
  if xml.find("<worksheet") >= 0 or xml.find("</worksheet") >= 0 or
     xml.find("<!") >= 0 or xml.find("<?") >= 0:
    failWrite(owner & " extension cannot contain declarations or the root")

proc writeSheetElement*(writer: XlsxStreamingWriter, kind: XlsxSheetElementKind,
                        xml: string) =
  ## Add a worksheet child element in the correct ECMA-376 position.
  ##
  ## Elements before `sheetData` must be supplied before the first row; they
  ## are kept in the output buffer until `<sheetData>` is opened. Elements
  ## after `sheetData` are buffered and emitted in schema order on `close`.
  ## `xml` must be one complete element whose local name matches `kind`; it is
  ## inserted verbatim, so callers are responsible for escaping attribute and
  ## text values. `sheetData` itself is managed by the writer.
  if writer.closed:
    failWrite("writer is closed")
  if kind == sekSheetData:
    failWrite("sheetData is managed by the writer")
  let expected = SheetElementNames[ord(kind)]
  if elementLocalName(xml) != expected:
    failWrite("expected a <" & expected & "> fragment, got: " & xml[0 ..< min(xml.len, 64)])
  if xml.find("</worksheet") >= 0 or xml.find("<worksheet") >= 0 or
     xml.find("<!") >= 0 or xml.find("<?") >= 0:
    failWrite("worksheet fragments cannot contain declarations or the root element")

  if ord(kind) < ord(sekSheetData) and writer.sheetDataStarted:
    failWrite("<" & expected & "> must be written before the first row")
  if kind != sekConditionalFormatting and writer.sheetElements[kind].len > 0:
    failWrite("worksheet element <" & expected & "> can only be written once")
  if writer.elementBytes + xml.len > MaxSheetElementBytes:
    failWrite("buffered worksheet elements exceed the configured limit")
  writer.sheetElements[kind].add(xml)
  inc writer.elementBytes, xml.len

proc appendPreSheetElements(writer: XlsxStreamingWriter) =
  ## Append the buffered elements that precede `sheetData`, in schema order.
  for kind in low(XlsxSheetElementKind) ..< sekSheetData:
    for fragment in writer.sheetElements[kind]:
      writer.buffer.add(fragment)

proc setProperties*(writer: XlsxStreamingWriter,
                    properties: readerTypes.XlsxDocumentProperties) =
  ## Set core, extended and custom document properties written on `close`.
  ##
  ## Custom property names must be non-empty and their kind must be one of the
  ## supported `vt` value types. An empty string omits the corresponding field.
  for item in properties.custom:
    if item.name.len == 0:
      failWrite("custom property name must not be empty")
  writer.properties = properties
  writer.hasProperties = true

proc setDimension*(writer: XlsxStreamingWriter, reference: string) =
  ## Set the worksheet `<dimension>` to an A1 range such as `A1:J100`.
  var fragment = newStringOfCap(reference.len + 32)
  fragment.add("<dimension ref=\"")
  addEscapedAttr(fragment, reference)
  fragment.add("\"/>")
  writer.writeSheetElement(sekDimension, fragment)

proc sameColumnStyle(a, b: readerTypes.XlsxColumnRange): bool {.inline.} =
  a.width == b.width and a.hidden == b.hidden and
    a.outlineLevel == b.outlineLevel and a.collapsed == b.collapsed

proc setColumns*(writer: XlsxStreamingWriter,
                 columns: openArray[readerTypes.XlsxColumnRange]) =
  ## Write typed `<col>` definitions, including hidden and outline state.
  ##
  ## Column positions are zero-based, matching the streaming reader; they are
  ## converted to the one-based `min` and `max` attributes of the schema.
  ## Adjacent columns with the same attributes are grouped into one `<col>`.
  ## The fragment is emitted in the `<cols>` position, so it must be supplied
  ## before the first row.
  if writer.closed:
    failWrite("writer is closed")
  if columns.len == 0:
    return
  var fragment = newStringOfCap(columns.len * 72 + 16)
  fragment.add("<cols>")
  var index = 0
  while index < columns.len:
    let current = columns[index]
    if current.first < 0 or current.first > current.last or
       current.last >= MaxExcelColumns:
      failWrite("invalid column range: " & $current.first & ":" & $current.last)
    if current.width >= 0 and not (current.width > 0.0 and current.width <= 255.0):
      failWrite("column width must be within 0 and 255: " & $current.width)
    if current.outlineLevel > 7:
      failWrite("column outline level must be within 0 and 7: " &
                $current.outlineLevel)
    var last = index
    while last + 1 < columns.len and
          columns[last + 1].first == columns[last].last + 1 and
          sameColumnStyle(current, columns[last + 1]):
      inc last
    fragment.add("<col min=\"")
    fragment.add($(current.first + 1))
    fragment.add("\" max=\"")
    fragment.add($(columns[last].last + 1))
    fragment.add('"')
    if current.width >= 0:
      fragment.add(" width=\"")
      appendNumber(fragment, current.width)
      fragment.add("\" customWidth=\"1\"")
    if current.hidden:
      fragment.add(" hidden=\"1\"")
    if current.outlineLevel >= 0:
      fragment.add(" outlineLevel=\"")
      fragment.add($current.outlineLevel)
      fragment.add('"')
    if current.collapsed:
      fragment.add(" collapsed=\"1\"")
    fragment.add("/>")
    index = last + 1
  fragment.add("</cols>")
  writer.writeSheetElement(sekCols, fragment)

proc setColumnWidths*(writer: XlsxStreamingWriter, widths: openArray[float]) =
  ## Set worksheet column widths, in Excel character units.
  ##
  ## Consecutive columns with the same width are grouped into one `<col>`
  ## element. This must be called before the first row; widths outside
  ## `0 .. 255` are rejected. Use `setColumns` for hidden or outlined columns.
  if writer.closed:
    failWrite("writer is closed")
  if widths.len == 0:
    return
  var columns = newSeq[readerTypes.XlsxColumnRange](widths.len)
  for i, width in widths:
    columns[i] = readerTypes.XlsxColumnRange(first: i, last: i, width: width)
  writer.setColumns(columns)

proc addBoolAttr(result: var string, name: string, value, default: bool) =
  if value != default:
    result.add(' ')
    result.add(name)
    if value: result.add("=\"1\"") else: result.add("=\"0\"")

proc addIntAttr(result: var string, name: string, value: int) =
  if value >= 0:
    result.add(' ')
    result.add(name)
    result.add("=\"")
    result.add($value)
    result.add('"')

proc addFloatAttr(result: var string, name: string, value: float) =
  if value < 0:
    return
  result.add(' ')
  result.add(name)
  result.add("=\"")
  # Split positions are often whole numbers; Excel writes them without a
  # trailing `.0`, while `appendNumber` keeps the float notation.
  if value <= 9_007_199_254_740_992.0 and value == float(int(value)):
    result.add($int(value))
  else:
    appendNumber(result, value)
  result.add('"')

proc addStringAttr(result: var string, name, value, default: string) =
  ## Append a string attribute when it differs from `default`.
  if value.len == 0 or value == default:
    return
  result.add(' ')
  result.add(name)
  result.add("=\"")
  addEscapedAttr(result, value)
  result.add('"')

proc sparklineTypeText(group: readerTypes.XlsxSparklineGroup): string =
  case group.kind
  of readerTypes.xskLine: "line"
  of readerTypes.xskColumn: "column"
  of readerTypes.xskStacked: "stacked"
  of readerTypes.xskUnknown:
    if group.kindText.len == 0:
      failWrite("sparkline type is unknown and has no raw value")
    group.kindText

proc sparklineAxisText(kind: readerTypes.XlsxSparklineAxisKind,
                       raw: string): string =
  case kind
  of readerTypes.xsakIndividual: "individual"
  of readerTypes.xsakGroup: "group"
  of readerTypes.xsakCustom: "custom"
  of readerTypes.xsakUnknown:
    if raw.len == 0:
      failWrite("sparkline axis type is unknown and has no raw value")
    raw

proc sparklineColorName(kind: readerTypes.XlsxSparklineColorKind): string =
  case kind
  of readerTypes.xsckSeries: "colorSeries"
  of readerTypes.xsckNegative: "colorNegative"
  of readerTypes.xsckAxis: "colorAxis"
  of readerTypes.xsckMarkers: "colorMarkers"
  of readerTypes.xsckFirst: "colorFirst"
  of readerTypes.xsckLast: "colorLast"
  of readerTypes.xsckHigh: "colorHigh"
  of readerTypes.xsckLow: "colorLow"

proc sparklineColorXml(color: readerTypes.XlsxSparklineColor): string =
  if color.rgb.len == 0 and color.theme.len == 0 and
     color.indexed.len == 0 and color.tint.len == 0:
    failWrite("sparkline color must set rgb, theme, indexed or tint")
  result = newStringOfCap(96)
  result.add "<x14:"
  result.add sparklineColorName(color.kind)
  addStringAttr(result, "rgb", color.rgb, "")
  addStringAttr(result, "theme", color.theme, "")
  addStringAttr(result, "indexed", color.indexed, "")
  addStringAttr(result, "tint", color.tint, "")
  result.add "/>"

proc sparklineGroupXml(group: readerTypes.XlsxSparklineGroup): string =
  if group.sparklines.len == 0:
    failWrite("sparkline group must contain at least one sparkline")
  result = newStringOfCap(256)
  result.add "<x14:sparklineGroup type=\""
  addEscapedAttr(result, sparklineTypeText(group))
  result.add('"')
  addBoolAttr(result, "displayHidden", group.displayHidden, false)
  addStringAttr(result, "minAxisType", sparklineAxisText(group.minAxis,
    group.minAxisText), "individual")
  addStringAttr(result, "maxAxisType", sparklineAxisText(group.maxAxis,
    group.maxAxisText), "group")
  addStringAttr(result, "min", group.minValue, "")
  addStringAttr(result, "max", group.maxValue, "")
  addFloatAttr(result, "lineWeight", group.lineWeight)
  addStringAttr(result, "displayEmptyCellsAs", group.emptyCells, "")
  addBoolAttr(result, "markers", group.markers, false)
  addBoolAttr(result, "high", group.high, false)
  addBoolAttr(result, "low", group.low, false)
  addBoolAttr(result, "first", group.first, false)
  addBoolAttr(result, "last", group.last, false)
  addBoolAttr(result, "negative", group.negative, false)
  addBoolAttr(result, "displayXAxis", group.displayXAxis, false)
  addBoolAttr(result, "rightToLeft", group.rightToLeft, false)
  result.add '>'
  for color in group.colors:
    result.add sparklineColorXml(color)
  result.add "<x14:sparklines>"
  for item in group.sparklines:
    if item.formula.len == 0 or item.location.len == 0:
      failWrite("sparkline needs both a formula and a destination cell")
    result.add "<x14:sparkline><xm:f>"
    addEscapedText(result, item.formula)
    result.add "</xm:f><xm:sqref>"
    addEscapedText(result, item.location)
    result.add "</xm:sqref></x14:sparkline>"
  result.add "</x14:sparklines></x14:sparklineGroup>"

proc sparklineExtXml(groups: seq[readerTypes.XlsxSparklineGroup]): string =
  result = newStringOfCap(512 * groups.len)
  result.add "<ext uri=\""
  result.add SparklineExtensionUri
  result.add "\"><x14:sparklineGroups xmlns:x14=\""
  result.add SparklineNamespace
  result.add "\" xmlns:xm=\""
  result.add SparklineDataNamespace
  result.add "\">"
  for group in groups:
    result.add sparklineGroupXml(group)
  result.add "</x14:sparklineGroups></ext>"

proc dropSparklineExtension(xml: string): string =
  ## Remove a previous sparkline `<ext>` from a raw worksheet `<extLst>`.
  let marker = "uri=\"" & SparklineExtensionUri & "\""
  let uriPos = xml.find(marker)
  if uriPos < 0:
    return xml
  var start = -1
  var pos = uriPos
  while pos >= 0:
    if pos + 4 <= xml.len and xml[pos ..< pos + 4] == "<ext" and
       (pos + 4 == xml.len or xml[pos + 4] in {' ', '\t', '\r', '\n', '>'}):
      start = pos
      break
    dec pos
  if start < 0:
    failWrite("malformed worksheet extension list around sparkline uri")
  let closePos = xml.find("</ext>", uriPos)
  if closePos < 0:
    failWrite("worksheet sparkline extension has no closing tag")
  result = xml[0 ..< start] & xml[closePos + 6 ..< xml.len]

proc mergeWorksheetExtensions(raw, sparklineExt: string): string =
  ## Append a sparkline extension to a raw worksheet `<extLst>`.
  let base = if sparklineExt.len == 0: raw else: dropSparklineExtension(raw)
  let closePos = base.rfind("</extLst>")
  if closePos < 0:
    failWrite("worksheet extension list has no closing tag")
  result = base[0 ..< closePos] & sparklineExt & base[closePos ..< base.len]

proc flushWorksheetExtensions(writer: XlsxStreamingWriter) =
  ## Emit the final worksheet `<extLst>` after `sheetData` has been closed.
  if not writer.hasRawExtensions and writer.sparklines.len == 0:
    return
  var sparklineExt = ""
  if writer.sparklines.len > 0:
    sparklineExt = sparklineExtXml(writer.sparklines)
  let xml = if writer.hasRawExtensions:
    mergeWorksheetExtensions(writer.rawExtensions, sparklineExt)
  else:
    "<extLst>" & sparklineExt & "</extLst>"
  writer.writeSheetElement(sekExtLst, xml)

proc setSparklines*(writer: XlsxStreamingWriter,
                    groups: seq[readerTypes.XlsxSparklineGroup]) =
  ## Write typed x14 sparkline groups in the final worksheet `<extLst>`.
  ##
  ## Non-default options, colours and source/destination pairs are serialized
  ## with escaped text. Calling this proc again appends more groups; a raw
  ## worksheet `<extLst>` set with `setWorksheetExtensions` is preserved and the
  ## generated sparkline extension replaces any earlier extension with the same
  ## reserved uri.
  if writer.closed:
    failWrite("writer is closed")
  for group in groups:
    discard sparklineGroupXml(group)
  writer.sparklines.add groups

proc addPanePositionAttr(result: var string, name: string,
                         value: readerTypes.XlsxPanePosition) =
  result.add(' ')
  result.add(name)
  result.add("=\"")
  case value
  of readerTypes.xppTopLeft: result.add("topLeft")
  of readerTypes.xppTopRight: result.add("topRight")
  of readerTypes.xppBottomLeft: result.add("bottomLeft")
  of readerTypes.xppBottomRight: result.add("bottomRight")
  result.add('"')

proc addPaneStateAttr(result: var string, state: readerTypes.XlsxPaneState) =
  case state
  of readerTypes.xpsNone: discard
  of readerTypes.xpsFrozen: result.add(" state=\"frozen\"")
  of readerTypes.xpsSplit: result.add(" state=\"split\"")
  of readerTypes.xpsFrozenSplit: result.add(" state=\"frozenSplit\"")

proc hasPane(pane: readerTypes.XlsxPane): bool =
  pane.state != readerTypes.xpsNone or pane.xSplit >= 0 or
    pane.ySplit >= 0 or pane.topLeftCell.len > 0

proc paneXml(pane: readerTypes.XlsxPane): string =
  if not hasPane(pane):
    return ""
  result = newStringOfCap(128)
  result.add("<pane")
  addFloatAttr(result, "xSplit", pane.xSplit)
  addFloatAttr(result, "ySplit", pane.ySplit)
  if pane.topLeftCell.len > 0:
    result.add(" topLeftCell=\"")
    addEscapedAttr(result, pane.topLeftCell)
    result.add('"')
  addPanePositionAttr(result, "activePane", pane.activePane)
  addPaneStateAttr(result, pane.state)
  result.add("/>")

proc selectionXml(selection: readerTypes.XlsxSelection): string =
  result = newStringOfCap(80)
  result.add("<selection")
  if selection.hasPane:
    addPanePositionAttr(result, "pane", selection.pane)
  if selection.activeCell.len > 0:
    result.add(" activeCell=\"")
    addEscapedAttr(result, selection.activeCell)
    result.add('"')
  if selection.sqref.len > 0:
    result.add(" sqref=\"")
    addEscapedAttr(result, selection.sqref)
    result.add('"')
  result.add("/>")

proc sheetViewXml(view: readerTypes.XlsxSheetView): string =
  result = newStringOfCap(192)
  result.add("<sheetView")
  addBoolAttr(result, "showFormulas", view.showFormulas, false)
  addBoolAttr(result, "showGridLines", view.showGridLines, true)
  addBoolAttr(result, "showRowColHeaders", view.showRowColHeaders, true)
  addBoolAttr(result, "showZeros", view.showZeros, true)
  addBoolAttr(result, "rightToLeft", view.rightToLeft, false)
  addBoolAttr(result, "tabSelected", view.tabSelected, false)
  addBoolAttr(result, "showOutlineSymbols", view.showOutlineSymbols, true)
  addBoolAttr(result, "defaultGridColor", view.defaultGridColor, true)
  if view.view.len > 0:
    result.add(" view=\"")
    addEscapedAttr(result, view.view)
    result.add('"')
  if view.topLeftCell.len > 0:
    result.add(" topLeftCell=\"")
    addEscapedAttr(result, view.topLeftCell)
    result.add('"')
  addIntAttr(result, "colorId", view.colorId)
  addIntAttr(result, "zoomScale", view.zoomScale)
  addIntAttr(result, "zoomScaleNormal", view.zoomScaleNormal)
  addIntAttr(result, "zoomScaleSheetLayoutView", view.zoomScaleSheetLayoutView)
  addIntAttr(result, "zoomScalePageLayoutView", view.zoomScalePageLayoutView)
  addIntAttr(result, "workbookViewId", view.workbookViewId)
  result.add('>')
  result.add(paneXml(view.pane))
  for selection in view.selections:
    result.add selectionXml(selection)
  result.add("</sheetView>")

proc writeSheetViews*(writer: XlsxStreamingWriter,
                      views: openArray[readerTypes.XlsxSheetView]) =
  ## Write typed worksheet views, including frozen or split panes.
  ##
  ## The fragment is emitted in the ECMA-376 `<sheetViews>` position, so it
  ## must be supplied before the first row. Boolean attributes that match
  ## their schema defaults and integer attributes below zero are omitted.
  if writer.closed:
    failWrite("writer is closed")
  if views.len == 0:
    return
  var fragment = newStringOfCap(views.len * 192 + 16)
  fragment.add("<sheetViews>")
  for view in views:
    fragment.add sheetViewXml(view)
  fragment.add("</sheetViews>")
  writer.writeSheetElement(sekSheetViews, fragment)

proc freezePanes*(writer: XlsxStreamingWriter, rows = 0, columns = 0,
                  topLeftCell = "") =
  ## Freeze `rows` top rows and/or `columns` left columns.
  ##
  ## The active pane is selected from the split: `bottomLeft` for rows only,
  ## `topRight` for columns only and `bottomRight` for both. At least one
  ## split is required. Call this before the first row.
  if rows < 0 or columns < 0:
    failWrite("freeze splits cannot be negative")
  if rows == 0 and columns == 0:
    failWrite("freezePanes needs at least one row or column")
  var view: readerTypes.XlsxSheetView
  view.workbookViewId = 0
  view.pane.state = readerTypes.xpsFrozen
  view.pane.topLeftCell = topLeftCell
  if rows > 0:
    view.pane.ySplit = float(rows)
  if columns > 0:
    view.pane.xSplit = float(columns)
  if columns > 0 and rows > 0:
    view.pane.activePane = readerTypes.xppBottomRight
  elif columns > 0:
    view.pane.activePane = readerTypes.xppTopRight
  else:
    view.pane.activePane = readerTypes.xppBottomLeft
  view.selections.add readerTypes.XlsxSelection(
    pane: view.pane.activePane, hasPane: true)
  writer.writeSheetViews([view])

proc setOutlinePr*(writer: XlsxStreamingWriter, value: readerTypes.XlsxOutlinePr) =
  ## Write `<sheetPr><outlinePr>` with the outline summary settings.
  ##
  ## Attributes matching the ECMA-376 defaults are omitted. This must be
  ## supplied before the first row.
  if writer.closed:
    failWrite("writer is closed")
  var inner = "<outlinePr"
  addBoolAttr(inner, "summaryBelow", value.summaryBelow, true)
  addBoolAttr(inner, "summaryRight", value.summaryRight, true)
  addBoolAttr(inner, "applyStyles", value.applyStyles, false)
  inner.add("/>")
  writer.writeSheetElement(sekSheetPr, "<sheetPr>" & inner & "</sheetPr>")

proc setSheetFormatPr*(writer: XlsxStreamingWriter,
                       value: readerTypes.XlsxSheetFormatPr) =
  ## Write `<sheetFormatPr>` with a default row height and outline depth.
  ##
  ## Negative values are omitted. Heights are written in points with the
  ## writer's shortest round-trip number format. This must be supplied before
  ## the first row.
  if writer.closed:
    failWrite("writer is closed")
  if value.defaultRowHeight >= 0 and not (value.defaultRowHeight <= 409.5):
    failWrite("default row height must be within 0 and 409.5 points: " &
              $value.defaultRowHeight)
  if value.outlineLevelRow > 7 or value.outlineLevelCol > 7:
    failWrite("sheet outline level must be within 0 and 7")
  var fragment = "<sheetFormatPr"
  if value.defaultRowHeight >= 0:
    fragment.add(" defaultRowHeight=\"")
    appendNumber(fragment, value.defaultRowHeight)
    fragment.add('"')
  addIntAttr(fragment, "outlineLevelRow", value.outlineLevelRow)
  addIntAttr(fragment, "outlineLevelCol", value.outlineLevelCol)
  fragment.add("/>")
  writer.writeSheetElement(sekSheetFormatPr, fragment)

proc orientationXml(value: readerTypes.XlsxOrientation): string =
  case value
  of readerTypes.xoUnspecified: ""
  of readerTypes.xoDefault: "default"
  of readerTypes.xoPortrait: "portrait"
  of readerTypes.xoLandscape: "landscape"

proc pageOrderXml(value: readerTypes.XlsxPageOrder): string =
  case value
  of readerTypes.xpoUnspecified: ""
  of readerTypes.xpoDownThenOver: "downThenOver"
  of readerTypes.xpoOverThenDown: "overThenDown"

proc setPrintOptions*(writer: XlsxStreamingWriter,
                      value: readerTypes.XlsxPrintOptions) =
  ## Write `<printOptions>` with the printable flags and centering.
  ##
  ## Attributes matching the ECMA-376 defaults are omitted. This element is
  ## emitted after `sheetData`, so it may be supplied before or after rows.
  if writer.closed:
    failWrite("writer is closed")
  var fragment = "<printOptions"
  addBoolAttr(fragment, "headings", value.headings, false)
  addBoolAttr(fragment, "gridLines", value.gridLines, false)
  addBoolAttr(fragment, "gridLinesSet", value.gridLinesSet, true)
  addBoolAttr(fragment, "horizontalCentered", value.horizontalCentered, false)
  addBoolAttr(fragment, "verticalCentered", value.verticalCentered, false)
  fragment.add("/>")
  writer.writeSheetElement(sekPrintOptions, fragment)

proc setPageMargins*(writer: XlsxStreamingWriter,
                     value: readerTypes.XlsxPageMargins) =
  ## Write `<pageMargins>` in inches. All six values must be non-negative.
  if writer.closed:
    failWrite("writer is closed")
  let margins = [value.left, value.right, value.top, value.bottom,
                 value.header, value.footer]
  for margin in margins:
    if margin < 0:
      failWrite("page margins must be non-negative: " & $margin)
  var fragment = newStringOfCap(160)
  fragment.add("<pageMargins")
  let names = ["left", "right", "top", "bottom", "header", "footer"]
  for i, margin in margins:
    fragment.add(' ')
    fragment.add(names[i])
    fragment.add("=\"")
    appendNumber(fragment, margin)
    fragment.add('"')
  fragment.add("/>")
  writer.writeSheetElement(sekPageMargins, fragment)

proc setPageSetup*(writer: XlsxStreamingWriter,
                   value: readerTypes.XlsxPageSetup) =
  ## Write `<pageSetup>` settings.
  ##
  ## Negative integers and unspecified orientation or page order are omitted.
  ## `cellComments` and `errors` are written as escaped strings so non-standard
  ## values from existing files survive a typed round trip. A `relationshipId`
  ## is emitted as a scoped `r:id` with its namespace declaration.
  if writer.closed:
    failWrite("writer is closed")
  var fragment = newStringOfCap(320)
  fragment.add("<pageSetup")
  addIntAttr(fragment, "paperSize", value.paperSize)
  addIntAttr(fragment, "scale", value.scale)
  addIntAttr(fragment, "fitToWidth", value.fitToWidth)
  addIntAttr(fragment, "fitToHeight", value.fitToHeight)
  addIntAttr(fragment, "firstPageNumber", value.firstPageNumber)
  addBoolAttr(fragment, "useFirstPageNumber", value.useFirstPageNumber, false)
  addIntAttr(fragment, "horizontalDpi", value.horizontalDpi)
  addIntAttr(fragment, "verticalDpi", value.verticalDpi)
  addIntAttr(fragment, "copies", value.copies)
  let orientation = orientationXml(value.orientation)
  if orientation.len > 0:
    fragment.add(" orientation=\"")
    fragment.add(orientation)
    fragment.add('"')
  let pageOrder = pageOrderXml(value.pageOrder)
  if pageOrder.len > 0:
    fragment.add(" pageOrder=\"")
    fragment.add(pageOrder)
    fragment.add('"')
  addBoolAttr(fragment, "blackAndWhite", value.blackAndWhite, false)
  addBoolAttr(fragment, "draft", value.draft, false)
  if value.cellComments.len > 0:
    fragment.add(" cellComments=\"")
    addEscapedAttr(fragment, value.cellComments)
    fragment.add('"')
  if value.errors.len > 0:
    fragment.add(" errors=\"")
    addEscapedAttr(fragment, value.errors)
    fragment.add('"')
  if value.relationshipId.len > 0:
    fragment.add(" xmlns:r=\"")
    fragment.add(DocumentRelationships)
    fragment.add("\" r:id=\"")
    addEscapedAttr(fragment, value.relationshipId)
    fragment.add('"')
  fragment.add("/>")
  writer.writeSheetElement(sekPageSetup, fragment)

proc setHeaderFooter*(writer: XlsxStreamingWriter,
                      value: readerTypes.XlsxHeaderFooter) =
  ## Write `<headerFooter>` with decoded header and footer formatting codes.
  ##
  ## The text is escaped once, so a string such as `&C&"Arial"&12Page &P` is
  ## stored as `&amp;C&amp;&quot;Arial&quot;&amp;12Page &amp;P`. Empty strings
  ## are skipped; attributes matching the ECMA-376 defaults are omitted.
  if writer.closed:
    failWrite("writer is closed")
  var fragment = newStringOfCap(128 +
    value.oddHeader.len + value.oddFooter.len + value.evenHeader.len +
    value.evenFooter.len + value.firstHeader.len + value.firstFooter.len)
  fragment.add("<headerFooter")
  addBoolAttr(fragment, "differentFirst", value.differentFirst, false)
  addBoolAttr(fragment, "differentOddEven", value.differentOddEven, false)
  addBoolAttr(fragment, "alignWithMargins", value.alignWithMargins, true)
  addBoolAttr(fragment, "scaleWithDoc", value.scaleWithDoc, true)
  fragment.add('>')
  let sections = [
    ("oddHeader", value.oddHeader), ("oddFooter", value.oddFooter),
    ("evenHeader", value.evenHeader), ("evenFooter", value.evenFooter),
    ("firstHeader", value.firstHeader), ("firstFooter", value.firstFooter)]
  for item in sections:
    let name = item[0]
    let text = item[1]
    if text.len == 0:
      continue
    fragment.add('<')
    fragment.add(name)
    fragment.add('>')
    addEscapedText(fragment, text)
    fragment.add("</")
    fragment.add(name)
    fragment.add('>')
  fragment.add("</headerFooter>")
  writer.writeSheetElement(sekHeaderFooter, fragment)

proc sheetProtectionXml(p: readerTypes.XlsxStreamSheetProtection): string =
  ## Serialize `<sheetProtection>` from the allowed-action model. An allowed
  ## editing action is written as `="0"`; a locked one is omitted (its default).
  result = "<sheetProtection sheet=\"1\""
  if p.objects: result.add " objects=\"1\""
  if p.scenarios: result.add " scenarios=\"1\""
  for action in ProtectedAction:
    if action notin {paSelectLockedCells, paSelectUnlockedCells} and
       action in p.allowed:
      result.add ' '
      result.add ooxmlAttribute(action)
      result.add "=\"0\""
    elif action in {paSelectLockedCells, paSelectUnlockedCells} and
         action notin p.allowed:
      result.add ' '
      result.add ooxmlAttribute(action)
      result.add "=\"1\""
  if p.password.len > 0:
    result.add " password=\""
    addEscapedAttr(result, p.password)
    result.add '"'
  if p.algorithmName.len > 0:
    result.add " algorithmName=\""
    addEscapedAttr(result, p.algorithmName)
    result.add '"'
  if p.hashValue.len > 0:
    result.add " hashValue=\""
    addEscapedAttr(result, p.hashValue)
    result.add '"'
  if p.saltValue.len > 0:
    result.add " saltValue=\""
    addEscapedAttr(result, p.saltValue)
    result.add '"'
  if p.spinCount > 0:
    result.add " spinCount=\""
    result.add($p.spinCount)
    result.add '"'
  result.add "/>"

proc setSheetProtection*(writer: XlsxStreamingWriter,
                         protection: readerTypes.XlsxStreamSheetProtection) =
  ## Write `<sheetProtection>` in the schema-ordered worksheet position.
  if writer.closed:
    failWrite("writer is closed")
  writer.writeSheetElement(sekSheetProtection, sheetProtectionXml(protection))

proc setWorkbookProtection*(writer: XlsxStreamingWriter,
                            protection: readerTypes.XlsxStreamWorkbookProtection) =
  ## Write `<workbookProtection>` in `xl/workbook.xml` on close.
  if writer.closed:
    failWrite("writer is closed")
  writer.workbookProtection = some(protection)

proc filterOperatorXml(value: readerTypes.XlsxFilterOperator): string =
  case value
  of readerTypes.xfoEqual: "equal"
  of readerTypes.xfoNotEqual: "notEqual"
  of readerTypes.xfoGreaterThan: "greaterThan"
  of readerTypes.xfoLessThan: "lessThan"
  of readerTypes.xfoGreaterThanOrEqual: "greaterThanOrEqual"
  of readerTypes.xfoLessThanOrEqual: "lessThanOrEqual"

proc filterValuesXml(values: readerTypes.XlsxFilterValues): string =
  result = newStringOfCap(values.values.len * 24 + 16)
  result.add("<filters")
  if values.blank:
    result.add(" blank=\"1\"")
  result.add('>')
  for value in values.values:
    result.add("<filter val=\"")
    addEscapedAttr(result, value)
    result.add("\"/>")
  result.add("</filters>")

proc customFiltersXml(value: readerTypes.XlsxCustomFilters): string =
  result = newStringOfCap(value.filters.len * 48 + 24)
  result.add("<customFilters")
  if value.useAnd:
    result.add(" and=\"1\"")
  result.add('>')
  for item in value.filters:
    result.add("<customFilter operator=\"")
    result.add filterOperatorXml(item.operator)
    result.add("\" val=\"")
    addEscapedAttr(result, item.value)
    result.add("\"/>")
  result.add("</customFilters>")

proc filterColumnXml(column: readerTypes.XlsxFilterColumn): string =
  result = newStringOfCap(96)
  result.add("<filterColumn colId=\"")
  result.add($column.colId)
  result.add('"')
  if column.hiddenButton:
    result.add(" hiddenButton=\"1\"")
  if not column.showButton:
    result.add(" showButton=\"0\"")
  var body = ""
  if column.hasFilters:
    body.add filterValuesXml(column.filters)
  if column.hasCustomFilters:
    body.add customFiltersXml(column.customFilters)
  if column.hasTop10: body.add "<top10/>"
  if column.hasDynamicFilter: body.add "<dynamicFilter/>"
  if column.hasColorFilter: body.add "<colorFilter/>"
  if column.hasIconFilter: body.add "<iconFilter/>"
  if column.hasExtensions: body.add "<extLst/>"
  if body.len == 0:
    result.add("/>")
  else:
    result.add('>')
    result.add body
    result.add("</filterColumn>")

proc sheetQualifier(writer: XlsxStreamingWriter): string =
  "'" & writer.sheetName.replace("'", "''") & "'!"

proc addDefinedName(writer: XlsxStreamingWriter, name, value: string,
                    sheetIndex: int, hidden: bool) =
  for i in 0 ..< writer.definedNames.len:
    if writer.definedNames[i].name == name and
       writer.definedNames[i].sheetIndex == sheetIndex:
      writer.definedNames[i].value = value
      writer.definedNames[i].hidden = hidden
      return
  writer.definedNames.add readerTypes.XlsxDefinedName(
    name: name, value: value, sheetIndex: sheetIndex, hidden: hidden)

proc setDefinedNames*(writer: XlsxStreamingWriter,
                      names: openArray[readerTypes.XlsxDefinedName]) =
  ## Add `names` to the workbook's defined names.
  ##
  ## A streaming workbook has one worksheet, so `sheetIndex` must be `-1`
  ## (workbook scope) or `0`. Empty names and values are rejected; names and
  ## values are escaped on write. Call this before `close`.
  if writer.closed:
    failWrite("writer is closed")
  for item in names:
    if item.name.len == 0 or item.value.len == 0:
      failWrite("defined names need a name and a value")
    if item.sheetIndex < -1 or item.sheetIndex > 0:
      failWrite("defined name sheet index must be -1 or 0: " &
                $item.sheetIndex)
  for item in names:
    writer.addDefinedName(item.name, item.value, item.sheetIndex, item.hidden)

proc absoluteRangeText(rng: readerTypes.XlsxCellRange): string =
  ## Absolute A1 reference for a parsed range, as used by built-in names.
  result = "$" & columnName(rng.firstCol + 1) & "$" & $(rng.firstRow + 1)
  if rng.lastRow != rng.firstRow or rng.lastCol != rng.firstCol:
    result.add(":$")
    result.add columnName(rng.lastCol + 1)
    result.add('$')
    result.add $(rng.lastRow + 1)

proc validPrintRange(range: readerTypes.XlsxCellRange): bool =
  range.firstRow >= 0 and range.firstCol >= 0 and
    range.lastRow >= range.firstRow and range.lastCol >= range.firstCol and
    range.lastRow < MaxExcelRows and range.lastCol < MaxExcelColumns

proc validTitleReference(value: string): bool =
  if value.len < 4 or value[0] != '$':
    return false
  let colon = value.find(':')
  if colon <= 1 or colon >= value.high:
    return false
  let first = value[0 ..< colon]
  let last = value[colon + 1 .. ^1]
  if first.len < 2 or first[0] != '$' or last.len < 2 or last[0] != '$':
    return false
  case first[1]
  of '0' .. '9':
    for part in [first, last]:
      for digit in part[1 .. ^1]:
        if digit notin {'0' .. '9'}: return false
    let firstRow = parseInt(first[1 .. ^1])
    let lastRow = parseInt(last[1 .. ^1])
    result = firstRow >= 1 and firstRow <= lastRow and lastRow <= MaxExcelRows
  of 'A' .. 'Z', 'a' .. 'z':
    var firstCol = 0
    var lastCol = 0
    for part in [first, last]:
      var column = 0
      for letter in part[1 .. ^1]:
        let digit =
          if letter >= 'A' and letter <= 'Z': ord(letter) - ord('A') + 1
          elif letter >= 'a' and letter <= 'z': ord(letter) - ord('a') + 1
          else: return false
        column = column * 26 + digit
      if part == first: firstCol = column else: lastCol = column
    result = firstCol >= 1 and firstCol <= lastCol and
             lastCol <= MaxExcelColumns
  else:
    result = false

proc setPrintArea*(writer: XlsxStreamingWriter,
                   ranges: openArray[readerTypes.XlsxCellRange]) =
  ## Define the worksheet print area with absolute A1 ranges.
  ##
  ## Each range is validated against the Excel sheet limits and qualified with
  ## the writer's sheet name. This adds or replaces the hidden
  ## `_xlnm.Print_Area` defined name in `xl/workbook.xml`.
  if writer.closed:
    failWrite("writer is closed")
  if ranges.len == 0:
    failWrite("print area needs at least one range")
  var value = ""
  for range in ranges:
    if not validPrintRange(range):
      failWrite("invalid print area range")
    if value.len > 0:
      value.add(',')
    value.add(writer.sheetQualifier)
    value.add(absoluteRangeText(range))
  writer.addDefinedName("_xlnm.Print_Area", value, 0, true)

proc setPrintTitles*(writer: XlsxStreamingWriter, rows, columns: string) =
  ## Define repeat rows and columns for printing.
  ##
  ## Both arguments accept comma-separated absolute references such as
  ## `$1:$1` or `$A:$C`; an empty string omits that group. At least one
  ## reference must be supplied. This adds or replaces the hidden
  ## `_xlnm.Print_Titles` defined name.
  if writer.closed:
    failWrite("writer is closed")
  var references: seq[string] = @[]
  for group in [rows, columns]:
    for part in group.split(','):
      let reference = part.strip
      if reference.len == 0:
        continue
      if not validTitleReference(reference):
        failWrite("invalid print title reference: " & reference)
      references.add reference
  if references.len == 0:
    failWrite("print titles need at least one row or column reference")
  var value = ""
  for reference in references:
    if value.len > 0:
      value.add(',')
    value.add(writer.sheetQualifier)
    value.add(reference)
  writer.addDefinedName("_xlnm.Print_Titles", value, 0, true)

proc validationTypeXml(value: readerTypes.XlsxDataValidationType): string =
  case value
  of readerTypes.xdvNone: ""
  of readerTypes.xdvWhole: "whole"
  of readerTypes.xdvDecimal: "decimal"
  of readerTypes.xdvDate: "date"
  of readerTypes.xdvTime: "time"
  of readerTypes.xdvTextLength: "textLength"
  of readerTypes.xdvList: "list"
  of readerTypes.xdvCustom: "custom"

proc validationOperatorXml(value: readerTypes.XlsxDataValidationOperator): string =
  case value
  of readerTypes.xdvoNone: ""
  of readerTypes.xdvoBetween: "between"
  of readerTypes.xdvoNotBetween: "notBetween"
  of readerTypes.xdvoEqual: "equal"
  of readerTypes.xdvoNotEqual: "notEqual"
  of readerTypes.xdvoGreaterThan: "greaterThan"
  of readerTypes.xdvoLessThan: "lessThan"
  of readerTypes.xdvoGreaterThanOrEqual: "greaterThanOrEqual"
  of readerTypes.xdvoLessThanOrEqual: "lessThanOrEqual"

proc validationErrorStyleXml(value: readerTypes.XlsxDataValidationErrorStyle): string =
  case value
  of readerTypes.xdveStop: "stop"
  of readerTypes.xdveWarning: "warning"
  of readerTypes.xdveInformation: "information"

proc addTextAttr(result: var string, name, value: string) =
  if value.len > 0:
    result.add(' ')
    result.add(name)
    result.add("=\"")
    addEscapedAttr(result, value)
    result.add('"')

proc dataValidationXml(validation: readerTypes.XlsxDataValidation): string =
  result = newStringOfCap(160 + validation.sqref.len + validation.formula1.len +
                          validation.formula2.len)
  result.add("<dataValidation")
  let kind = validationTypeXml(validation.kind)
  if kind.len > 0:
    result.add(" type=\"")
    result.add(kind)
    result.add('"')
  let operator = validationOperatorXml(validation.operator)
  if operator.len > 0:
    result.add(" operator=\"")
    result.add(operator)
    result.add('"')
  addBoolAttr(result, "allowBlank", validation.allowBlank, false)
  addBoolAttr(result, "showDropDown", validation.showDropDown, false)
  addBoolAttr(result, "showInputMessage", validation.showInputMessage, false)
  addBoolAttr(result, "showErrorMessage", validation.showErrorMessage, false)
  let errorStyle = validationErrorStyleXml(validation.errorStyle)
  if errorStyle != "stop":
    result.add(" errorStyle=\"")
    result.add(errorStyle)
    result.add('"')
  addTextAttr(result, "promptTitle", validation.promptTitle)
  addTextAttr(result, "prompt", validation.prompt)
  addTextAttr(result, "errorTitle", validation.errorTitle)
  addTextAttr(result, "error", validation.error)
  result.add(" sqref=\"")
  addEscapedAttr(result, validation.sqref)
  result.add('"')

  var body = ""
  if validation.formula1.len > 0:
    body.add("<formula1>")
    addEscapedText(body, qualifyFormula(validation.formula1))
    body.add("</formula1>")
  if validation.formula2.len > 0:
    body.add("<formula2>")
    addEscapedText(body, qualifyFormula(validation.formula2))
    body.add("</formula2>")
  if validation.extensionXml.len > 0:
    validateExtensionXml(validation.extensionXml, "dataValidation")
    body.add validation.extensionXml
  if body.len == 0:
    result.add("/>")
  else:
    result.add('>')
    result.add body
    result.add("</dataValidation>")

proc setDataValidations*(writer: XlsxStreamingWriter,
                         validations: openArray[readerTypes.XlsxDataValidation]) =
  ## Write typed worksheet data validation rules.
  ##
  ## One `<dataValidations>` element is emitted in its ECMA-376 position after
  ## `sheetData`, so rules may be supplied before or after the first row but
  ## only once and before `close`. `sqref` is escaped verbatim; callers should
  ## use comma-separated A1 ranges. Formula text is decoded and escaped once.
  ## An `extensionXml` field must be a single `<extLst>` fragment and is
  ## inserted verbatim after the formulas.
  if writer.closed:
    failWrite("writer is closed")
  if validations.len == 0:
    failWrite("dataValidations needs at least one validation")
  var body = newStringOfCap(128 * validations.len)
  for validation in validations:
    if validation.sqref.len == 0:
      failWrite("dataValidation needs an sqref range")
    for segment in validation.sqref.split(','):
      if segment.strip.len == 0:
        failWrite("dataValidation has an empty sqref range")
    body.add dataValidationXml(validation)
  let xml = "<dataValidations count=\"" & $validations.len & "\">" & body &
            "</dataValidations>"
  writer.writeSheetElement(sekDataValidations, xml)

proc cfTypeXml(rule: readerTypes.XlsxCfRule): string =
  case rule.kind
  of readerTypes.xcfUnknown: rule.typeText
  of readerTypes.xcfCellIs: "cellIs"
  of readerTypes.xcfExpression: "expression"
  of readerTypes.xcfColorScale: "colorScale"
  of readerTypes.xcfDataBar: "dataBar"
  of readerTypes.xcfIconSet: "iconSet"
  of readerTypes.xcfTop10: "top10"
  of readerTypes.xcfAboveAverage: "aboveAverage"
  of readerTypes.xcfDuplicateValues: "duplicateValues"
  of readerTypes.xcfUniqueValues: "uniqueValues"
  of readerTypes.xcfContainsText: "containsText"

proc cfOperatorXml(rule: readerTypes.XlsxCfRule): string =
  case rule.operator
  of readerTypes.xcfopNone: rule.operatorText
  of readerTypes.xcfopBetween: "between"
  of readerTypes.xcfopNotBetween: "notBetween"
  of readerTypes.xcfopEqual: "equal"
  of readerTypes.xcfopNotEqual: "notEqual"
  of readerTypes.xcfopGreaterThan: "greaterThan"
  of readerTypes.xcfopLessThan: "lessThan"
  of readerTypes.xcfopGreaterThanOrEqual: "greaterThanOrEqual"
  of readerTypes.xcfopLessThanOrEqual: "lessThanOrEqual"
  of readerTypes.xcfopContainsText: "containsText"
  of readerTypes.xcfopNotContains: "notContains"
  of readerTypes.xcfopBeginsWith: "beginsWith"
  of readerTypes.xcfopEndsWith: "endsWith"

proc cfvoTypeXml(cfvo: readerTypes.XlsxCfvo): string =
  case cfvo.kind
  of readerTypes.xcfvoNone: cfvo.typeText
  of readerTypes.xcfvoNum: "num"
  of readerTypes.xcfvoPercent: "percent"
  of readerTypes.xcfvoPercentile: "percentile"
  of readerTypes.xcfvoMin: "min"
  of readerTypes.xcfvoMax: "max"
  of readerTypes.xcfvoFormula: "formula"
  of readerTypes.xcfvoAutoMin: "autoMin"
  of readerTypes.xcfvoAutoMax: "autoMax"

proc cfvoXml(cfvo: readerTypes.XlsxCfvo): string =
  result = "<cfvo"
  let kind = cfvoTypeXml(cfvo)
  if kind.len > 0:
    result.add(" type=\"")
    addEscapedAttr(result, kind)
    result.add('"')
  if cfvo.value.len > 0:
    result.add(" val=\"")
    addEscapedAttr(result, cfvo.value)
    result.add('"')
  result.add("/>")

proc cfColorXml(color: readerTypes.XlsxCfColor): string =
  result = "<color"
  addTextAttr(result, "rgb", color.rgb)
  addTextAttr(result, "theme", color.theme)
  addTextAttr(result, "indexed", color.indexed)
  addTextAttr(result, "tint", color.tint)
  result.add("/>")

proc colorScaleXml(scale: readerTypes.XlsxCfColorScale): string =
  result = "<colorScale>"
  for cfvo in scale.cfvos: result.add cfvoXml(cfvo)
  for color in scale.colors: result.add cfColorXml(color)
  result.add("</colorScale>")

proc hasCfColor(color: readerTypes.XlsxCfColor): bool =
  color.rgb.len > 0 or color.theme.len > 0 or color.indexed.len > 0 or
    color.tint.len > 0

proc dataBarXml(bar: readerTypes.XlsxCfDataBar): string =
  result = "<dataBar"
  if not bar.showValue: result.add(" showValue=\"0\"")
  result.add('>')
  for cfvo in bar.cfvos: result.add cfvoXml(cfvo)
  if hasCfColor(bar.color): result.add cfColorXml(bar.color)
  result.add("</dataBar>")

proc iconSetXml(icons: readerTypes.XlsxCfIconSet): string =
  result = "<iconSet"
  if icons.iconSet.len > 0:
    result.add(" iconSet=\"")
    addEscapedAttr(result, icons.iconSet)
    result.add('"')
  if not icons.showValue: result.add(" showValue=\"0\"")
  if icons.reverse: result.add(" reverse=\"1\"")
  result.add('>')
  for cfvo in icons.cfvos: result.add cfvoXml(cfvo)
  result.add("</iconSet>")

proc cfRuleXml(rule: readerTypes.XlsxCfRule): string =
  let typeName = cfTypeXml(rule)
  if typeName.len == 0:
    failWrite("conditional formatting rule needs a type")
  result = newStringOfCap(128 + 64 * rule.formulas.len)
  result.add("<cfRule type=\"")
  addEscapedAttr(result, typeName)
  result.add('"')
  addIntAttr(result, "dxfId", rule.dxfId)
  addIntAttr(result, "priority", rule.priority)
  var operator = cfOperatorXml(rule)
  if operator.len == 0 and rule.kind == readerTypes.xcfCellIs:
    operator = "between"
  if operator.len > 0:
    result.add(" operator=\"")
    addEscapedAttr(result, operator)
    result.add('"')
  addTextAttr(result, "text", rule.text)
  if rule.stopIfTrue: result.add(" stopIfTrue=\"1\"")
  case rule.kind
  of readerTypes.xcfTop10:
    if rule.percent: result.add(" percent=\"1\"")
    if rule.bottom: result.add(" bottom=\"1\"")
    addIntAttr(result, "rank", rule.rank)
  of readerTypes.xcfAboveAverage:
    if not rule.aboveAverage: result.add(" aboveAverage=\"0\"")
    if rule.equalAverage: result.add(" equalAverage=\"1\"")
    addIntAttr(result, "stdDev", rule.stdDev)
  else: discard

  var body = ""
  for formula in rule.formulas:
    body.add("<formula>")
    addEscapedText(body, qualifyFormula(formula))
    body.add("</formula>")
  case rule.kind
  of readerTypes.xcfColorScale:
    body.add colorScaleXml(rule.colorScale)
  of readerTypes.xcfDataBar:
    body.add dataBarXml(rule.dataBar)
  of readerTypes.xcfIconSet:
    body.add iconSetXml(rule.iconSet)
  else: discard
  if rule.extensionXml.len > 0:
    validateExtensionXml(rule.extensionXml, "cfRule")
    body.add rule.extensionXml
  if body.len == 0:
    result.add("/>")
  else:
    result.add('>')
    result.add body
    result.add("</cfRule>")

proc supportedCfRule(rule: readerTypes.XlsxCfRule): bool =
  case rule.kind
  of readerTypes.xcfCellIs, readerTypes.xcfExpression,
     readerTypes.xcfColorScale, readerTypes.xcfDataBar,
     readerTypes.xcfIconSet, readerTypes.xcfTop10,
     readerTypes.xcfAboveAverage, readerTypes.xcfDuplicateValues,
     readerTypes.xcfUniqueValues, readerTypes.xcfContainsText: true
  else: false

proc setConditionalFormatting*(writer: XlsxStreamingWriter,
                               formats: openArray[
                                 readerTypes.XlsxConditionalFormatting]) =
  ## Write typed worksheet conditional formatting rules.
  ##
  ## Each `<conditionalFormatting>` is buffered in its ECMA-376 position after
  ## `sheetData`, so blocks may be supplied before or after the first row but
  ## only before `close`. `sqref` and formulas are decoded and escaped once.
  ## A rule `extensionXml` must be a single `<extLst>` fragment and is emitted
  ## verbatim after the rule body. Core and compatibility rule kinds are
  ## supported; only an unrecognised `xcfUnknown` rule is rejected.
  if writer.closed:
    failWrite("writer is closed")
  if formats.len == 0:
    failWrite("conditionalFormatting needs at least one block")
  for format in formats:
    if format.sqref.len == 0:
      failWrite("conditionalFormatting needs an sqref range")
    for segment in format.sqref.split(','):
      if segment.strip.len == 0:
        failWrite("conditionalFormatting has an empty sqref range")
    if format.rules.len == 0:
      failWrite("conditionalFormatting needs at least one cfRule")
    for rule in format.rules:
      if not supportedCfRule(rule):
        failWrite("conditional formatting rule type is not writable yet: " &
                  cfTypeXml(rule))
      case rule.kind
      of readerTypes.xcfColorScale:
        if rule.colorScale.cfvos.len < 2 or rule.colorScale.colors.len < 2:
          failWrite("colorScale needs at least two cfvo and two color entries")
      of readerTypes.xcfDataBar:
        if rule.dataBar.cfvos.len < 2:
          failWrite("dataBar needs at least two cfvo entries")
      of readerTypes.xcfIconSet:
        if rule.iconSet.cfvos.len < 2:
          failWrite("iconSet needs at least two cfvo entries")
      else: discard
  var body = newStringOfCap(256 * formats.len)
  for format in formats:
    body.add("<conditionalFormatting sqref=\"")
    addEscapedAttr(body, format.sqref)
    body.add("\">")
    for rule in format.rules:
      body.add cfRuleXml(rule)
    body.add("</conditionalFormatting>")
  writer.writeSheetElement(sekConditionalFormatting, body)

proc setWorksheetExtensions*(writer: XlsxStreamingWriter, xml: string) =
  ## Set a raw worksheet-level `<extLst>` fragment for the final schema slot.
  ##
  ## This preserves x14 conditional formatting and other opaque extensions
  ## that the typed model does not interpret. The fragment is validated now and
  ## emitted on close, after any typed sparkline groups have been merged into
  ## it. It cannot contain declarations or the worksheet root element.
  if writer.closed:
    failWrite("writer is closed")
  if writer.hasRawExtensions:
    failWrite("worksheet extensions can only be set once")
  validateExtensionXml(xml, "worksheet")
  writer.rawExtensions = xml
  writer.hasRawExtensions = true

proc autoFilterXml(filter: readerTypes.XlsxAutoFilter): string =
  result = newStringOfCap(160)
  result.add("<autoFilter ref=\"")
  addEscapedAttr(result, filter.range.reference)
  result.add('"')
  if filter.disableFilter:
    result.add(" disableFilter=\"1\"")
  var body = ""
  for column in filter.columns:
    body.add filterColumnXml(column)
  if filter.extensionXml.len > 0:
    validateExtensionXml(filter.extensionXml, "autoFilter")
    body.add filter.extensionXml
  if body.len == 0:
    result.add("/>")
  else:
    result.add('>')
    result.add body
    result.add("</autoFilter>")

proc setAutoFilter*(writer: XlsxStreamingWriter,
                    filter: readerTypes.XlsxAutoFilter) =
  ## Write a typed worksheet autoFilter and its hidden workbook defined name.
  ##
  ## The fragment is buffered in the ECMA-376 `<autoFilter>` position after
  ## `sheetData`, so it may be supplied before or after the first row, but only
  ## once and before `close`. Filter references and values are escaped;
  ## `extensionXml` is inserted verbatim after the filter columns and must be a
  ## single `<extLst>` fragment. A hidden `_xlnm._FilterDatabase` defined name
  ## is added to `workbook.xml`.
  if writer.closed:
    failWrite("writer is closed")
  if filter.range.reference.len == 0 or filter.range.firstRow < 0 or
     filter.range.firstCol < 0 or filter.range.lastRow < filter.range.firstRow or
     filter.range.lastCol < filter.range.firstCol:
    failWrite("autoFilter needs a valid A1 range")
  let width = filter.range.lastCol - filter.range.firstCol + 1
  for column in filter.columns:
    if column.colId < 0 or column.colId >= width:
      failWrite("autoFilter column outside the filter range: " & $column.colId)
    if column.hasCustomFilters and column.customFilters.filters.len > 2:
      failWrite("customFilters accepts at most two conditions")
  let xml = autoFilterXml(filter)
  writer.writeSheetElement(sekAutoFilter, xml)
  writer.addDefinedName("_xlnm._FilterDatabase",
    writer.sheetQualifier & absoluteRangeText(filter.range), 0, true)

proc tableColumnXml(column: readerTypes.XlsxTableColumn): string =
  result = newStringOfCap(64 + column.name.len)
  result.add("<tableColumn")
  addIntAttr(result, "id", column.id)
  addTextAttr(result, "name", column.name)
  addTextAttr(result, "totalsRowFunction", column.totalsRowFunction)
  addTextAttr(result, "totalsRowLabel", column.totalsRowLabel)
  result.add("/>")

proc tableXml(table: readerTypes.XlsxTable): string =
  result = newStringOfCap(256 + 64 * table.columns.len)
  result.add(XmlHeader & "<table xmlns=\"" & MainNamespace & "\"")
  addIntAttr(result, "id", table.id)
  addTextAttr(result, "name", table.name)
  addTextAttr(result, "displayName", table.displayName)
  addTextAttr(result, "ref", table.reference)
  result.add(" totalsRowShown=\"")
  if table.totalsRowShown: result.add('1') else: result.add('0')
  result.add("\">")
  if table.autoFilterRef.len > 0:
    result.add("<autoFilter ref=\"")
    addEscapedAttr(result, table.autoFilterRef)
    result.add("\"/>")
  result.add("<tableColumns count=\"")
  result.add($table.columns.len)
  result.add("\">")
  for column in table.columns:
    result.add tableColumnXml(column)
  result.add("</tableColumns>")
  if table.styleInfo.name.len > 0:
    result.add("<tableStyleInfo name=\"")
    addEscapedAttr(result, table.styleInfo.name)
    result.add("\" showFirstColumn=\"")
    if table.styleInfo.showFirstColumn: result.add('1') else: result.add('0')
    result.add("\" showLastColumn=\"")
    if table.styleInfo.showLastColumn: result.add('1') else: result.add('0')
    result.add("\" showRowStripes=\"")
    if table.styleInfo.showRowStripes: result.add('1') else: result.add('0')
    result.add("\" showColumnStripes=\"")
    if table.styleInfo.showColumnStripes: result.add('1') else: result.add('0')
    result.add("\"/>")
  result.add("</table>")

proc validTableReference(value: string): bool =
  let colon = value.find(':')
  result = colon > 0 and colon < value.high and
    value[0 ..< colon].strip.len > 0 and value[colon + 1 .. ^1].strip.len > 0

proc allocRelId(writer: XlsxStreamingWriter): string =
  ## Allocate the next unique worksheet relationship id.
  inc writer.relCount
  result = "rId" & $writer.relCount

proc setTables*(writer: XlsxStreamingWriter,
                tables: openArray[readerTypes.XlsxTable]) =
  ## Write typed worksheet tables and their OPC parts.
  ##
  ## Each table is emitted as `xl/tables/tableN.xml`, related from
  ## `xl/worksheets/_rels/sheet1.xml.rels` and listed in one schema-ordered
  ## `<tableParts count="N">` element. The caller does not control part names;
  ## `XlsxTable.partName` is ignored. References, names and column names are
  ## escaped once. Table ids and names must be unique, and column names must be
  ## unique within a table (case-insensitively). Call this before `close`.
  if writer.closed:
    failWrite("writer is closed")
  if tables.len == 0:
    failWrite("setTables needs at least one table")
  for i, table in tables:
    if table.id < 1 or table.name.len == 0 or table.displayName.len == 0 or
       not validTableReference(table.reference):
      failWrite("table needs a positive id, names and a valid A1 reference")
    if table.autoFilterRef.len > 0 and
       not validTableReference(table.autoFilterRef):
      failWrite("table autoFilter needs a valid A1 reference")
    if table.columns.len == 0:
      failWrite("table needs at least one column")
    for j, column in table.columns:
      if column.id < 1 or column.name.len == 0:
        failWrite("table column needs a positive id and a name")
      for other in table.columns[0 ..< j]:
        if other.name.toLowerAscii == column.name.toLowerAscii:
          failWrite("duplicate table column name: " & column.name)
    for other in tables[0 ..< i]:
      if other.id == table.id:
        failWrite("duplicate table id: " & $table.id)
      if other.name.toLowerAscii == table.name.toLowerAscii or
         other.displayName.toLowerAscii == table.displayName.toLowerAscii:
        failWrite("duplicate table name: " & table.name)

  var relIds: seq[string] = @[]
  for i in 0 ..< tables.len:
    relIds.add writer.allocRelId()
  var fragment = newStringOfCap(64 + 40 * tables.len)
  fragment.add("<tableParts count=\"")
  fragment.add($tables.len)
  fragment.add("\" xmlns:r=\"")
  fragment.add(DocumentRelationships)
  fragment.add("\">")
  for relId in relIds:
    fragment.add("<tablePart r:id=\"")
    fragment.add(relId)
    fragment.add("\"/>")
  fragment.add("</tableParts>")
  writer.writeSheetElement(sekTableParts, fragment)
  for i, table in tables:
    writer.tables.add table
    writer.rels.add XlsxSheetRelationship(
      id: relIds[i],
      kind: DocumentRelationships & "/table",
      target: "../tables/table" & $(writer.tables.len) & ".xml")

proc sheetRelsXml(rels: seq[XlsxSheetRelationship]): string =
  result = newStringOfCap(128 + 160 * rels.len)
  result.add(XmlHeader & "<Relationships xmlns=\"" & RelationshipsNamespace &
             "\">")
  for rel in rels:
    result.add("<Relationship Id=\"")
    result.add(rel.id)
    result.add("\" Type=\"")
    result.add(rel.kind)
    result.add("\" Target=\"")
    result.add(rel.target)
    result.add("\"/>")
  result.add("</Relationships>")

proc validCommentReference(value: string): bool =
  ## Accept a plain A1 cell reference without a sheet qualifier.
  var pos = 0
  while pos < value.len and value[pos] in {'A' .. 'Z'}:
    inc pos
  result = pos > 0 and pos < value.len
  if not result: return
  for i in pos ..< value.len:
    if value[i] notin {'0' .. '9'}:
      return false

proc commentPosition(value: string): tuple[row, col: int] =
  ## Convert a plain A1 reference to zero-based row and column.
  result.row = -1
  result.col = -1
  var pos = 0
  var col = 0
  while pos < value.len and value[pos] in {'A' .. 'Z'}:
    col = col * 26 + ord(value[pos]) - ord('A') + 1
    inc pos
  if pos >= value.len: return
  var row = 0
  for i in pos ..< value.len:
    if value[i] notin {'0' .. '9'}:
      return
    row = row * 10 + ord(value[i]) - ord('0')
  if row < 1: return
  result.row = row - 1
  result.col = col - 1

proc validateCommentFragment(xml, expected: string) =
  if elementLocalName(xml) != expected or xml.find("<!") >= 0 or
     xml.find("<?") >= 0:
    failWrite("comment fragment must be a raw <" & expected & "> element")

proc commentAuthors(comments: openArray[readerTypes.XlsxComment]): seq[string] =
  ## Build the `<authors>` list from stable, consistent author ids.
  var maxId = -1
  for comment in comments:
    if comment.authorId > maxId:
      maxId = comment.authorId
  if maxId < 0:
    failWrite("comment authorId must be non-negative")
  result = newSeq[string](maxId + 1)
  var assigned = newSeq[bool](maxId + 1)
  for comment in comments:
    if comment.authorId < 0 or comment.authorId > maxId or
       comment.author.len == 0:
      failWrite("comment needs a non-negative authorId and an author")
    let index = comment.authorId
    if assigned[index]:
      if result[index] != comment.author:
        failWrite("conflicting author for authorId " & $index)
    else:
      result[index] = comment.author
      assigned[index] = true
  for i in 0 .. maxId:
    if not assigned[i]:
      failWrite("missing author for authorId " & $i)

proc commentsXml(comments: openArray[readerTypes.XlsxComment]): string =
  let authors = commentAuthors(comments)
  result = newStringOfCap(512 + 128 * comments.len)
  result.add(XmlHeader & "<comments xmlns=\"" & MainNamespace &
             "\"><authors>")
  for author in authors:
    result.add("<author>")
    addEscapedText(result, author)
    result.add("</author>")
  result.add("</authors><commentList>")
  for comment in comments:
    result.add("<comment ref=\"")
    addEscapedAttr(result, comment.reference)
    result.add("\" authorId=\"")
    result.add($comment.authorId)
    result.add("\"")
    if comment.shapeId.len > 0:
      result.add(" shapeId=\"")
      addEscapedAttr(result, comment.shapeId)
      result.add("\"")
    result.add(">")
    if comment.textXml.len > 0:
      validateCommentFragment(comment.textXml, "text")
      result.add comment.textXml
    else:
      result.add("<text><t>")
      addEscapedText(result, comment.text)
      result.add("</t></text>")
    result.add("</comment>")
  result.add("</commentList></comments>")

proc fallbackShapeXml(comment: readerTypes.XlsxComment, index: int): string =
  let position = commentPosition(comment.reference)
  if position.row < 0 or position.col < 0:
    failWrite("comment needs a valid A1 reference: " & comment.reference)
  let left = 59.25 + 48.0 * float(position.col)
  let top = max(1.5, 15.0 * float(position.row) - 7.5)
  result = "<v:shape id=\"_x0000_s" & $(1026 + index) &
    "\" type=\"#_x0000_t202\" style='position:absolute;margin-left:" &
    $left & "pt;margin-top:" & $top &
    "pt;width:108pt;height:59.25pt;z-index:" & $(index + 1) &
    ";visibility:hidden' fillcolor=\"#ffffe1\" o:insetmode=\"auto\">" &
    "<v:fill color2=\"#ffffe1\"/><v:shadow color=\"black\" obscured=\"t\"/>" &
    "<v:path o:connecttype=\"none\"/><v:textbox " &
    "style='mso-direction-alt:auto'><div style='text-align:left'></div>" &
    "</v:textbox><x:ClientData ObjectType=\"Note\">" &
    "<x:MoveWithCells/><x:SizeWithCells/><x:Anchor>" &
    $(position.col + 1) & ", 15, " & $max(0, position.row - 1) &
    ", 2, " & $(position.col + 3) & ", 31, " & $(position.row + 1) &
    ", 1</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>" &
    $position.row & "</x:Row><x:Column>" & $position.col &
    "</x:Column></x:ClientData></v:shape>"

proc vmlDrawingXml(comments: openArray[readerTypes.XlsxComment]): string =
  result = newStringOfCap(512 + 512 * comments.len)
  result.add("<xml xmlns:v=\"" & VmlNamespaceV & "\"\n xmlns:o=\"" &
    VmlNamespaceO & "\"\n xmlns:x=\"" & VmlNamespaceX & "\">\n" &
    " <o:shapelayout v:ext=\"edit\">\n" &
    "  <o:idmap v:ext=\"edit\" data=\"1\"/>\n" &
    " </o:shapelayout><v:shapetype id=\"_x0000_t202\" " &
    "coordsize=\"21600,21600\" o:spt=\"202\"\n" &
    "  path=\"m,l,21600r21600,l21600,xe\">\n" &
    "  <v:stroke joinstyle=\"miter\"/>\n" &
    "  <v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/>\n" &
    " </v:shapetype>")
  for i, comment in comments:
    if comment.shapeXml.len > 0:
      validateCommentFragment(comment.shapeXml, "shape")
      if comment.shapeXml.find("ClientData") < 0:
        failWrite("comment VML shape needs <x:ClientData>")
      result.add comment.shapeXml
    else:
      result.add fallbackShapeXml(comment, i)
  result.add("</xml>")

proc setComments*(writer: XlsxStreamingWriter,
                  comments: openArray[readerTypes.XlsxComment]) =
  ## Write legacy notes, their VML drawing and the package bookkeeping.
  ##
  ## The setter emits one `xl/comments1.xml` part, one
  ## `xl/drawings/vmlDrawing1.vml` part, a schema-ordered `<legacyDrawing>`
  ## element and the matching worksheet relationships and content types.
  ## Raw `textXml` and `shapeXml` fragments are copied verbatim; otherwise
  ## text is escaped once and a default note shape is generated. Author ids
  ## must be consistent and gap-free. Call this before `close`.
  if writer.closed:
    failWrite("writer is closed")
  if writer.comments.len > 0:
    failWrite("comments have already been set")
  if comments.len == 0:
    failWrite("setComments needs at least one comment")
  for comment in comments:
    if not validCommentReference(comment.reference):
      failWrite("comment needs a plain A1 reference: " & comment.reference)
    if comment.textXml.len > 0:
      validateCommentFragment(comment.textXml, "text")
    if comment.shapeXml.len > 0:
      validateCommentFragment(comment.shapeXml, "shape")
      if comment.shapeXml.find("ClientData") < 0:
        failWrite("comment VML shape needs <x:ClientData>")
  discard commentAuthors(comments)

  let legacyId = writer.allocRelId()
  writer.rels.add XlsxSheetRelationship(
    id: legacyId, kind: DocumentRelationships & "/vmlDrawing",
    target: "../drawings/vmlDrawing1.vml")
  let commentsId = writer.allocRelId()
  writer.rels.add XlsxSheetRelationship(
    id: commentsId, kind: DocumentRelationships & "/comments",
    target: "../comments1.xml")
  writer.writeSheetElement(sekLegacyDrawing,
    "<legacyDrawing r:id=\"" & legacyId & "\" xmlns:r=\"" &
    DocumentRelationships & "\"/>")
  for comment in comments:
    writer.comments.add comment

proc mediaExtension(image: readerTypes.XlsxImage): string =
  ## Derive a safe lowercase media extension from a part name or MIME type.
  if image.mediaPart.len > 0:
    let slash = image.mediaPart.rfind('/')
    let name = if slash >= 0: image.mediaPart[slash + 1 .. ^1] else: image.mediaPart
    let dot = name.rfind('.')
    if dot > 0 and dot < name.high:
      result = name[dot + 1 .. ^1].toLowerAscii
  if result.len == 0:
    case image.mediaType.toLowerAscii
    of "image/png": result = "png"
    of "image/jpeg", "image/jpg": result = "jpeg"
    of "image/gif": result = "gif"
    of "image/bmp": result = "bmp"
    else: discard
  if result.len == 0 or result.len > 10:
    failWrite("image needs a known media extension or MIME type")
  for character in result:
    if not (character in {'a' .. 'z', '0' .. '9'}):
      failWrite("invalid image media extension: " & result)

proc mediaTypeFor(image: readerTypes.XlsxImage, extension: string): string =
  ## Resolve the content type used for an emitted media part.
  if image.mediaType.len > 0:
    result = image.mediaType.toLowerAscii
    if not result.startsWith("image/"):
      failWrite("image media type must start with image/: " & image.mediaType)
  else:
    case extension
    of "png": result = "image/png"
    of "jpeg", "jpg": result = "image/jpeg"
    of "gif": result = "image/gif"
    of "bmp": result = "image/bmp"
    else: discard
  if result.len == 0:
    failWrite("cannot determine image media type for ." & extension)

proc imageExtentFor(image: readerTypes.XlsxImage): tuple[width, height: int64] =
  ## Use typed extents when present, otherwise derive them from the header.
  if image.anchor.width > 0 and image.anchor.height > 0:
    result.width = image.anchor.width
    result.height = image.anchor.height
  else:
    if image.data.len == 0:
      failWrite("image needs data or explicit extents")
    let size = imageSize(image.data)
    if size.width <= 0 or size.height <= 0:
      failWrite("cannot determine image dimensions from its header")
    result.width = int64(size.width) * EmuPerPixel
    result.height = int64(size.height) * EmuPerPixel
  if result.width <= 0 or result.height <= 0:
    failWrite("image extent must be positive")

proc imageOrigin(image: readerTypes.XlsxImage): tuple[x, y: int64] =
  ## Use explicit EMU coordinates, or default cell geometry for cell anchors.
  if image.anchor.posX >= 0 and image.anchor.posY >= 0:
    result.x = image.anchor.posX
    result.y = image.anchor.posY
    return
  case image.anchor.kind
  of readerTypes.xiakAbsolute:
    failWrite("absolute image anchor needs posX and posY")
  of readerTypes.xiakTwoCell, readerTypes.xiakOneCell:
    if image.anchor.fromCol < 0 or image.anchor.fromRow < 0 or
       image.anchor.fromCol >= MaxExcelColumns or
       image.anchor.fromRow >= MaxExcelRows:
      failWrite("image anchor needs a valid from cell")
    if image.anchor.fromColOffset < 0 or image.anchor.fromRowOffset < 0:
      failWrite("image anchor offsets cannot be negative")
    result.x = int64(image.anchor.fromCol) * DefaultColumnEmu +
      image.anchor.fromColOffset
    result.y = int64(image.anchor.fromRow) * DefaultRowEmu +
      image.anchor.fromRowOffset
  else:
    failWrite("unsupported image anchor kind")

proc validateImageAnchor(image: readerTypes.XlsxImage) =
  ## Validate anchor coordinates before any relationship id is allocated.
  case image.anchor.kind
  of readerTypes.xiakTwoCell:
    if image.anchor.toCol < 0 or image.anchor.toRow < 0 or
       image.anchor.toCol >= MaxExcelColumns or
       image.anchor.toRow >= MaxExcelRows:
      failWrite("two-cell image anchor needs a valid to cell")
    if image.anchor.toColOffset < 0 or image.anchor.toRowOffset < 0:
      failWrite("two-cell image anchor offsets cannot be negative")
    if image.anchor.toCol < image.anchor.fromCol or
       (image.anchor.toCol == image.anchor.fromCol and
        image.anchor.toRow < image.anchor.fromRow):
      failWrite("two-cell image anchor must end after it starts")
    if image.anchor.editAs.len > 0 and image.anchor.editAs != "oneCell" and
       image.anchor.editAs != "twoCell" and image.anchor.editAs != "absolute":
      failWrite("invalid image editAs value: " & image.anchor.editAs)
  of readerTypes.xiakOneCell:
    discard
  of readerTypes.xiakAbsolute:
    discard
  else:
    failWrite("only two-cell, one-cell and absolute image anchors can be written")
  discard imageExtentFor(image)
  discard imageOrigin(image)

proc addImagePoint(result: var string, name: string, col, row: int,
                   colOffset, rowOffset: int64) =
  ## Append one `<xdr:from>` or `<xdr:to>` cell point.
  result.add("<xdr:" & name & "><xdr:col>" & $col & "</xdr:col><xdr:colOff>" &
             $colOffset & "</xdr:colOff><xdr:row>" & $row & "</xdr:row>" &
             "<xdr:rowOff>" & $rowOffset & "</xdr:rowOff></xdr:" & name & ">")

proc addImagePicture(result: var string, image: readerTypes.XlsxImage, id: int,
                     relId: string, origin: tuple[x, y: int64],
                     extent: tuple[width, height: int64]) =
  ## Append the common `<xdr:pic>` subtree of a drawing anchor.
  let name = if image.name.len > 0: image.name else: "Picture " & $id
  result.add("<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"" & $id & "\" name=\"")
  addEscapedAttr(result, name)
  result.add('"')
  if image.description.len > 0:
    result.add(" descr=\"")
    addEscapedAttr(result, image.description)
    result.add('"')
  result.add("/><xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/>" &
             "</xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed=\"" &
             relId & "\"/><a:stretch><a:fillRect/></a:stretch>" &
             "</xdr:blipFill><xdr:spPr><a:xfrm><a:off x=\"" & $origin.x &
             "\" y=\"" & $origin.y & "\"/><a:ext cx=\"" & $extent.width &
             "\" cy=\"" & $extent.height &
             "\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/>" &
             "</a:prstGeom></xdr:spPr></xdr:pic>")

proc setImages*(writer: XlsxStreamingWriter,
                images: openArray[readerTypes.XlsxImage]) =
  ## Write pictures, their drawing part and the package bookkeeping.
  ##
  ## Each image becomes `xl/media/imageN.ext`, related from
  ## `xl/drawings/drawing1.xml` and listed in one schema-ordered `<drawing>`
  ## element. Two-cell, one-cell and absolute anchors are supported; extents
  ## come from `XlsxImageAnchor` or, when absent, from `imageSize(data)` at 96
  ## DPI. Cell anchors without explicit EMU offsets use default Excel column
  ## and row sizes. The caller does not control part names. Call this before
  ## `close`; relationship ids are shared with `setTables` and `setComments`.
  if writer.closed:
    failWrite("writer is closed")
  if writer.images.len > 0:
    failWrite("images have already been set")
  if images.len == 0:
    failWrite("setImages needs at least one image")
  var extensions = newSeq[string](images.len)
  var mediaTypes = newSeq[string](images.len)
  for i, image in images:
    if image.data.len == 0:
      failWrite("image needs raw data")
    extensions[i] = mediaExtension(image)
    mediaTypes[i] = mediaTypeFor(image, extensions[i])
    validateImageAnchor(image)

  if writer.images.len == 0 and writer.charts.len == 0:
    let drawingId = writer.allocRelId()
    writer.rels.add XlsxSheetRelationship(
      id: drawingId, kind: DocumentRelationships & "/drawing",
      target: "../drawings/drawing1.xml")
    writer.writeSheetElement(sekDrawing,
      "<drawing r:id=\"" & drawingId & "\" xmlns:r=\"" &
      DocumentRelationships & "\"/>")
  for i, image in images:
    writer.images.add image
    writer.imageExtensions.add extensions[i]
    writer.imageMediaTypes.add mediaTypes[i]

proc addChartTitle(result: var string, chart: readerTypes.XlsxChart) =
  result.add("<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>" &
             "<a:pPr><a:defRPr/></a:pPr><a:r><a:rPr lang=\"en-US\"/><a:t>")
  addEscapedText(result, chart.title)
  result.add("</a:t></a:r></a:p></c:rich></c:tx><c:layout/>" &
             "<c:overlay val=\"0\"/></c:title><c:autoTitleDeleted val=\"0\"/>")

proc addChartSeries(result: var string, series: readerTypes.XlsxChartSeries,
                    index: int) =
  result.add("<c:ser><c:idx val=\"" & $index & "\"/><c:order val=\"" &
             $index & "\"/>")
  if series.name.len > 0 or series.nameRef.len > 0:
    result.add("<c:tx><c:strRef><c:f>")
    addEscapedText(result, series.nameRef)
    result.add("</c:f>")
    if series.name.len > 0:
      result.add("<c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>")
      addEscapedText(result, series.name)
      result.add("</c:v></c:pt></c:strCache>")
    result.add("</c:strRef></c:tx>")
  result.add("<c:cat><c:strRef><c:f>")
  addEscapedText(result, series.categoryRef)
  result.add("</c:f></c:strRef></c:val><c:val><c:numRef><c:f>")
  addEscapedText(result, series.valueRef)
  result.add("</c:f></c:numRef></c:val></c:ser>")

proc chartXml(chart: readerTypes.XlsxChart): string =
  ## Serialize one chart with the schema-ordered elements Excel expects.
  let chartElement =
    case chart.chartType
    of readerTypes.xctBar: "barChart"
    of readerTypes.xctPie: "pieChart"
    of readerTypes.xctScatter: "scatterChart"
    else: "lineChart"
  let axesXml =
    case chart.chartType
    of readerTypes.xctPie: ""
    else:
      "<c:catAx><c:axId val=\"1\"/><c:scaling><c:orientation " &
      "val=\"minMax\"/></c:scaling><c:delete val=\"0\"/>" &
      "<c:axPos val=\"b\"/><c:crossAx val=\"2\"/></c:catAx>" &
      "<c:valAx><c:axId val=\"2\"/><c:scaling><c:orientation " &
      "val=\"minMax\"/></c:scaling><c:delete val=\"0\"/>" &
      "<c:axPos val=\"l\"/><c:crossAx val=\"1\"/></c:valAx>"
  var plotExtras: string
  case chart.chartType
  of readerTypes.xctBar:
    plotExtras = "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>" &
                 "<c:varyColors val=\"0\"/>"
  of readerTypes.xctPie:
    plotExtras = "<c:varyColors val=\"0\"/>"
  of readerTypes.xctScatter:
    plotExtras = "<c:scatterStyle val=\"lineMarker\"/><c:varyColors val=\"0\"/>"
  else:
    plotExtras = "<c:grouping val=\"standard\"/><c:varyColors val=\"0\"/>"
  result = newStringOfCap(512 + 512 * chart.series.len)
  result.add(XmlHeader & "<c:chartSpace xmlns:c=\"" & ChartNamespace &
             "\" xmlns:a=\"" & DrawingMlNamespace & "\" xmlns:r=\"" &
             DocumentRelationships & "\"><c:lang val=\"en-US\"/>" &
             "<c:roundedCorners val=\"0\"/><c:chart>")
  result.addChartTitle(chart)
  result.add("<c:plotArea><c:layout/><c:" & chartElement & ">" & plotExtras)
  for i, series in chart.series:
    result.addChartSeries(series, i)
  case chart.chartType
  of readerTypes.xctLine:
    result.add("<c:marker val=\"1\"/><c:smooth val=\"0\"/>")
  else: discard
  if chart.chartType != readerTypes.xctPie:
    result.add("<c:axId val=\"1\"/><c:axId val=\"2\"/>")
  result.add("</c:" & chartElement & ">" & axesXml &
             "</c:plotArea><c:legend><c:legendPos val=\"r\"/>" &
             "<c:layout/><c:overlay val=\"0\"/></c:legend>" &
             "<c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"gap\"/>" &
             "</c:chart></c:chartSpace>")

proc chartDrawingXml(charts: openArray[readerTypes.XlsxChart],
                     images: openArray[readerTypes.XlsxImage]): string =
  ## Serialize pictures and chart frames into one schema-ordered drawing part.
  result = newStringOfCap(512 + 1024 * (charts.len + images.len))
  result.add(XmlHeader & "<xdr:wsDr xmlns:xdr=\"" & DrawingNamespace &
             "\" xmlns:a=\"" & DrawingMlNamespace & "\" xmlns:r=\"" &
             DocumentRelationships & "\">")
  for i, image in images:
    let id = if image.id > 0: image.id else: i + 2
    let relId = "rId" & $(i + 1)
    let extent = imageExtentFor(image)
    let origin = imageOrigin(image)
    case image.anchor.kind
    of readerTypes.xiakTwoCell:
      result.add("<xdr:twoCellAnchor")
      if image.anchor.editAs.len > 0:
        result.add(" editAs=\"")
        addEscapedAttr(result, image.anchor.editAs)
        result.add('"')
      result.add('>')
      result.addImagePoint("from", image.anchor.fromCol,
        image.anchor.fromRow, image.anchor.fromColOffset,
        image.anchor.fromRowOffset)
      result.addImagePoint("to", image.anchor.toCol,
        image.anchor.toRow, image.anchor.toColOffset,
        image.anchor.toRowOffset)
      addImagePicture(result, image, id, relId, origin, extent)
      result.add("<xdr:clientData/></xdr:twoCellAnchor>")
    of readerTypes.xiakOneCell:
      result.add("<xdr:oneCellAnchor>")
      result.addImagePoint("from", image.anchor.fromCol,
        image.anchor.fromRow, image.anchor.fromColOffset,
        image.anchor.fromRowOffset)
      result.add("<xdr:ext cx=\"" & $extent.width & "\" cy=\"" &
                 $extent.height & "\"/>")
      addImagePicture(result, image, id, relId, origin, extent)
      result.add("<xdr:clientData/></xdr:oneCellAnchor>")
    of readerTypes.xiakAbsolute:
      result.add("<xdr:absoluteAnchor><xdr:pos x=\"" & $origin.x &
                 "\" y=\"" & $origin.y & "\"/><xdr:ext cx=\"" &
                 $extent.width & "\" cy=\"" & $extent.height & "\"/>")
      addImagePicture(result, image, id, relId, origin, extent)
      result.add("<xdr:clientData/></xdr:absoluteAnchor>")
    else:
      failWrite("unsupported image anchor kind")
  for i, chart in charts:
    let id = if chart.id > 0: chart.id else: images.len + i + 2
    let name = if chart.name.len > 0: chart.name else: "Chart " & $(i + 1)
    let relId = "rId" & $(images.len + i + 1)
    case chart.anchor.kind
    of readerTypes.xiakTwoCell:
      result.add("<xdr:twoCellAnchor>")
      result.addImagePoint("from", chart.anchor.fromCol,
        chart.anchor.fromRow, chart.anchor.fromColOffset,
        chart.anchor.fromRowOffset)
      result.addImagePoint("to", chart.anchor.toCol,
        chart.anchor.toRow, chart.anchor.toColOffset,
        chart.anchor.toRowOffset)
    of readerTypes.xiakOneCell:
      result.add("<xdr:oneCellAnchor>")
      result.addImagePoint("from", chart.anchor.fromCol,
        chart.anchor.fromRow, chart.anchor.fromColOffset,
        chart.anchor.fromRowOffset)
      result.add("<xdr:ext cx=\"" & $chart.anchor.width & "\" cy=\"" &
                 $chart.anchor.height & "\"/>")
    of readerTypes.xiakAbsolute:
      result.add("<xdr:absoluteAnchor><xdr:pos x=\"" &
                 $chart.anchor.posX & "\" y=\"" & $chart.anchor.posY &
                 "\"/><xdr:ext cx=\"" & $chart.anchor.width & "\" cy=\"" &
                 $chart.anchor.height & "\"/>")
    else:
      failWrite("unsupported chart anchor kind")
    result.add("<xdr:graphicFrame macro=\"\">" &
               "<xdr:nvGraphicFramePr><xdr:cNvPr id=\"" & $id & "\" name=\"")
    addEscapedAttr(result, name)
    result.add('"')
    if chart.description.len > 0:
      result.add(" descr=\"")
      addEscapedAttr(result, chart.description)
      result.add('"')
    result.add("/><xdr:cNvGraphicFramePr><a:graphicFrameLocks/>" &
               "</xdr:cNvGraphicFramePr></xdr:nvGraphicFramePr>" &
               "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/>" &
               "</xdr:xfrm><a:graphic><a:graphicData uri=\"" &
               ChartNamespace & "\"><c:chart xmlns:c=\"" & ChartNamespace &
               "\" xmlns:r=\"" & DocumentRelationships & "\" r:id=\"" &
               relId & "\"/></a:graphicData></a:graphic>" &
               "</xdr:graphicFrame><xdr:clientData/>")
    case chart.anchor.kind
    of readerTypes.xiakTwoCell:
      result.add("</xdr:twoCellAnchor>")
    of readerTypes.xiakOneCell:
      result.add("</xdr:oneCellAnchor>")
    of readerTypes.xiakAbsolute:
      result.add("</xdr:absoluteAnchor>")
    else: discard
  result.add("</xdr:wsDr>")

proc chartDrawingRelsXml(images: openArray[readerTypes.XlsxImage],
                         extensions: openArray[string],
                         chartCount: int): string =
  result = newStringOfCap(128 + 160 * (images.len + chartCount))
  result.add(XmlHeader & "<Relationships xmlns=\"" & RelationshipsNamespace &
             "\">")
  for i, extension in extensions:
    result.add("<Relationship Id=\"rId" & $(i + 1) & "\" Type=\"" &
               DocumentRelationships & "/image\" Target=\"../media/image" &
               $(i + 1) & "." & extension & "\"/>")
  for i in 0 ..< chartCount:
    result.add("<Relationship Id=\"rId" & $(images.len + i + 1) &
               "\" Type=\"" & DocumentRelationships & "/chart\" " &
               "Target=\"../charts/chart" & $(i + 1) & ".xml\"/>")
  result.add("</Relationships>")

proc setCharts*(writer: XlsxStreamingWriter,
                charts: openArray[readerTypes.XlsxChart]) =
  ## Write bar/column, line, pie and scatter charts with their drawing part.
  ##
  ## Charts and images share `xl/drawings/drawing1.xml` and one schema-ordered
  ## `<drawing>` worksheet element. Call this and `setImages` before `close`;
  ## relationships are allocated once in that order. Every chart needs a
  ## supported two-cell, one-cell or absolute anchor and at least one series.
  if writer.closed:
    failWrite("writer is closed")
  if writer.charts.len > 0:
    failWrite("charts have already been set")
  if charts.len == 0:
    failWrite("setCharts needs at least one chart")
  for chart in charts:
    if chart.chartType == readerTypes.xctUnknown:
      failWrite("unknown chart types cannot be written")
    if chart.series.len == 0:
      failWrite("chart needs at least one series")
    case chart.anchor.kind
    of readerTypes.xiakTwoCell, readerTypes.xiakOneCell,
       readerTypes.xiakAbsolute:
      discard
    else:
      failWrite("unsupported chart anchor kind")

  if writer.images.len == 0 and writer.charts.len == 0:
    let drawingId = writer.allocRelId()
    writer.rels.add XlsxSheetRelationship(
      id: drawingId, kind: DocumentRelationships & "/drawing",
      target: "../drawings/drawing1.xml")
    writer.writeSheetElement(sekDrawing,
      "<drawing r:id=\"" & drawingId & "\" xmlns:r=\"" &
      DocumentRelationships & "\"/>")
  for chart in charts:
    writer.charts.add chart

proc writeSheetChunk(writer: XlsxStreamingWriter, chunk: string) =
  if writer.options.compression:
    writer.deflatedSheet.writeChunk(chunk)
  else:
    writer.sheet.writeChunk(chunk)

proc finishSheetEntry(writer: XlsxStreamingWriter) =
  if writer.options.compression:
    writer.deflatedSheet.finishEntry()
  else:
    writer.sheet.finishEntry()

proc flushBuffer(writer: XlsxStreamingWriter) =
  if writer.buffer.len > 0:
    writer.writeSheetChunk(writer.buffer)
    writer.buffer.setLen(0)

proc appendBuffer(writer: XlsxStreamingWriter, chunk: string) =
  writer.buffer.add(chunk)
  if writer.buffer.len >= writer.options.chunkSize:
    writer.flushBuffer()

proc openStreamingWriter*(path: string, sheetName = "Sheet1",
                          options = defaultWriteOptions()): XlsxStreamingWriter =
  ## Create a new workbook at `path` and start its only worksheet.
  ##
  ## Rows must be written with increasing numbers. Call `close` to finish the
  ## worksheet, styles, package parts and ZIP archive.
  if options.chunkSize <= 0:
    failWrite("chunkSize must be positive")
  validateSheetName(sheetName)
  result = XlsxStreamingWriter(
    zip: openZipWriter(path),
    options: options,
    sheetName: sheetName,
    registry: newFormatRegistry(),
    buffer: newStringOfCap(max(options.chunkSize, 4096)))
  if options.compression:
    result.deflatedSheet = result.zip.beginDeflatedEntry(
      "xl/worksheets/sheet1.xml", options.compressionLevel,
      options.compressionBlockSize, options.compressionThreads)
  else:
    result.sheet = result.zip.beginEntry("xl/worksheets/sheet1.xml")
  result.buffer.add(XmlHeader & "<worksheet xmlns=\"" & MainNamespace & "\">")
  if options.stringMode == wsmSharedTemp:
    result.stringPath = uniqueTempPath("xl-shared")
    try:
      result.stringFile = syncio.open(result.stringPath, fmWrite)
    except IOError as ex:
      failWrite("cannot create shared strings file: " & ex.msg)

proc registerStyle*(writer: XlsxStreamingWriter, style: Style): int =
  ## Register `style` and return the `cellXfs` id to put in `XlsxWriteCell.style`.
  ##
  ## With `XlsxWriteOptions.stylesDocument` this reuses an equal existing record
  ## and appends to that document; otherwise it uses the local format registry.
  if writer.options.stylesDocument != nil:
    writer.options.stylesDocument.registerStyle(style)
  else:
    writer.registry.registerFormat(style)

proc beginRow*(writer: XlsxStreamingWriter, row: int,
               options: XlsxWriteRowOptions) =
  ## Start row `row` with presentation `options`.
  ##
  ## The row must be greater than every previous row. A positive height is
  ## written in points with `customHeight="1"`; `hidden`, `outlineLevel` and
  ## `collapsed` are emitted when set.
  if writer.closed:
    failWrite("writer is closed")
  if writer.activeRow != 0:
    failWrite("row " & $writer.activeRow & " was not ended")
  validateExcelRow(row)
  if row <= writer.lastRow:
    failWrite("rows must be written in ascending order")
  if not writer.sheetDataStarted:
    writer.appendPreSheetElements()
    writer.buffer.add("<sheetData>")
    writer.sheetDataStarted = true
    writer.flushBuffer()
  var attributes = ""
  if options.height > 0.0:
    if not (options.height <= 409.5):
      failWrite("row height must be within 0 and 409.5 points: " &
                $options.height)
    attributes = " ht=\"" & formatNumber(options.height) &
                 "\" customHeight=\"1\""
  if options.hidden:
    attributes.add(" hidden=\"1\"")
  if options.outlineLevel > 7:
    failWrite("row outline level must be within 0 and 7: " &
              $options.outlineLevel)
  if options.outlineLevel >= 0:
    attributes.add(" outlineLevel=\"" & $options.outlineLevel & "\"")
  if options.collapsed:
    attributes.add(" collapsed=\"1\"")
  writer.appendBuffer("<row r=\"" & $row & "\"" & attributes & ">")
  writer.activeRow = row
  writer.lastColumn = 0

proc beginRow*(writer: XlsxStreamingWriter, row: int, height = 0.0) =
  ## Start row `row` with an optional height in points.
  ## Use the `XlsxWriteRowOptions` overload for hidden or outlined rows.
  writer.beginRow(row, XlsxWriteRowOptions(height: height))

proc endRow*(writer: XlsxStreamingWriter) =
  ## Finish the row started by `beginRow`.
  if writer.closed or writer.activeRow == 0:
    failWrite("no row is open")
  writer.appendBuffer("</row>")
  writer.lastRow = writer.activeRow
  writer.activeRow = 0
  writer.lastColumn = 0

proc appendSharedString(writer: XlsxStreamingWriter, value: string): int =
  var fragment = newStringOfCap(value.len + 64)
  fragment.add("<si><t")
  if needsPreserve(value):
    fragment.add(" xml:space=\"preserve\"")
  fragment.add('>')
  addEscapedText(fragment, value)
  fragment.add("</t></si>")
  try:
    writer.stringFile.write(fragment)
  except IOError as ex:
    failWrite("cannot write shared strings file: " & ex.msg)
  result = writer.stringCount
  inc writer.stringCount

proc appendSharedString(writer: XlsxStreamingWriter, runs: RichTexts): int =
  var fragment = serializeRichText(runs, "si")
  try:
    writer.stringFile.write(fragment)
  except IOError as ex:
    failWrite("cannot write shared strings file: " & ex.msg)
  result = writer.stringCount
  inc writer.stringCount

proc isValidA1Ref(value: string): bool =
  ## Accept a plain `A1` or `A1:B2` reference with optional `$` markers.
  var i = 0
  proc parseOne(): bool =
    if i < value.len and value[i] == '$': inc i
    let colStart = i
    while i < value.len and value[i] in {'A'..'Z', 'a'..'z'}: inc i
    if i == colStart: return false
    if i - colStart > 3: return false
    if i < value.len and value[i] == '$': inc i
    let rowStart = i
    while i < value.len and value[i] in {'0'..'9'}: inc i
    result = i > rowStart
  if not parseOne(): return false
  if i < value.len and value[i] == ':':
    inc i
    if not parseOne(): return false
  result = i == value.len

proc isLargeInteger(cell: XlsxWriteCell): bool {.inline.} =
  if not cell.hasInteger:
    return false
  if cell.integerText.len > 0:
    exceedsExactInteger(cell.integerText)
  else:
    exceedsExactInteger(cell.integer)

proc integerDigits(cell: XlsxWriteCell): string {.inline.} =
  if cell.integerText.len > 0:
    cell.integerText
  else:
    formatInteger(cell.integer)

proc cellLocation(writer: XlsxStreamingWriter, column: int): string =
  "cell " & columnName(column) & $writer.activeRow

proc writeCell*(writer: XlsxStreamingWriter, column: int, cell: XlsxWriteCell) =
  ## Write `cell` at `column` in the currently open row.
  ##
  ## Columns are one-based and must be written in ascending order, so gaps are
  ## simply skipped. An empty row is allowed.
  if writer.closed or writer.activeRow == 0:
    failWrite("no row is open")
  validateExcelColumn(column)
  if column <= writer.lastColumn:
    failWrite("columns must be written in ascending order")
  if cell.style < 0:
    failWrite("style id cannot be negative")
  if cell.kind == wckEmpty and cell.formula.len > 0:
    failWrite("empty cells cannot have formulas")
  if cell.arrayFormula:
    if cell.formula.len == 0:
      failWrite("array formula requires a formula at " &
                cellLocation(writer, column))
    if cell.arrayRef.len == 0:
      failWrite("array formula requires arrayRef at " &
                cellLocation(writer, column))
    if not isValidA1Ref(cell.arrayRef):
      failWrite("invalid arrayRef '" & cell.arrayRef & "' at " &
                cellLocation(writer, column))
    if cell.dynamicArray:
      writer.hasDynamicArrays = true
  elif cell.arrayRef.len > 0:
    failWrite("arrayRef requires arrayFormula at " &
              cellLocation(writer, column))
  if cell.kind in {wckText, wckRichText, wckError}:
    validateCellText(cell.text, cellLocation(writer, column))
  if cell.kind == wckRichText:
    for run in cell.riches:
      validateCellText(run.text, cellLocation(writer, column))
  let storeAsText = isLargeInteger(cell) and writer.options.largeIntegersAsText
  var digits = ""
  if storeAsText:
    digits = cell.integerDigits()
    validateCellText(digits, cellLocation(writer, column))

  let hasFormula = cell.formula.len > 0
  var xml = newStringOfCap(max(cell.text.len, digits.len) + 128)
  xml.add("<c r=\"")
  xml.add(columnName(column))
  xml.add($writer.activeRow)
  xml.add('"')
  if cell.style != 0:
    xml.add(" s=\"")
    xml.add($cell.style)
    xml.add('"')
  if cell.dynamicArray:
    xml.add(" cm=\"1\"")
  case cell.kind
  of wckNumber:
    if storeAsText:
      if hasFormula:
        xml.add(" t=\"str\"")
      elif writer.options.stringMode == wsmInline:
        xml.add(" t=\"inlineStr\"")
      else:
        xml.add(" t=\"s\"")
  of wckBoolean:
    xml.add(" t=\"b\"")
  of wckError:
    xml.add(" t=\"e\"")
  of wckText, wckRichText:
    if hasFormula:
      xml.add(" t=\"str\"")
    elif writer.options.stringMode == wsmInline:
      xml.add(" t=\"inlineStr\"")
    else:
      xml.add(" t=\"s\"")
  of wckEmpty:
    discard
  if cell.kind == wckEmpty:
    xml.add("/>")
    writer.appendBuffer(xml)
    writer.lastColumn = column
    return
  xml.add('>')
  if hasFormula:
    if cell.arrayFormula:
      xml.add("<f t=\"array\" ref=\"")
      addEscapedAttr(xml, cell.arrayRef)
      xml.add("\">")
    else:
      xml.add("<f>")
    if writer.options.qualifyFutureFunctions:
      addEscapedText(xml, qualifyFormula(cell.formula))
    else:
      addEscapedText(xml, cell.formula)
    xml.add("</f>")
  case cell.kind
  of wckNumber:
    if storeAsText:
      if hasFormula:
        xml.add("<v>")
        addEscapedText(xml, digits)
        xml.add("</v>")
      elif writer.options.stringMode == wsmInline:
        xml.add("<is><t>")
        addEscapedText(xml, digits)
        xml.add("</t></is>")
      else:
        xml.add("<v>")
        xml.add($writer.appendSharedString(digits))
        xml.add("</v>")
    elif cell.hasInteger:
      xml.add("<v>")
      if cell.integerText.len > 0:
        xml.add(cell.integerText)
      else:
        appendInteger(xml, cell.integer)
      xml.add("</v>")
    else:
      xml.add("<v>")
      appendNumber(xml, cell.number)
      xml.add("</v>")
  of wckBoolean:
    xml.add("<v>")
    xml.add(if cell.boolean: '1' else: '0')
    xml.add("</v>")
  of wckError:
    xml.add("<v>")
    addEscapedText(xml, cell.text)
    xml.add("</v>")
  of wckText:
    if hasFormula:
      xml.add("<v>")
      addEscapedText(xml, cell.text)
      xml.add("</v>")
    elif writer.options.stringMode == wsmInline:
      xml.add("<is><t")
      if needsPreserve(cell.text):
        xml.add(" xml:space=\"preserve\"")
      xml.add('>')
      addEscapedText(xml, cell.text)
      xml.add("</t></is>")
    else:
      xml.add("<v>")
      xml.add($writer.appendSharedString(cell.text))
      xml.add("</v>")
  of wckRichText:
    if hasFormula:
      xml.add("<v>")
      addEscapedText(xml, cell.text)
      xml.add("</v>")
    elif writer.options.stringMode == wsmInline:
      xml.add serializeRichText(cell.riches, "is")
    else:
      xml.add("<v>")
      xml.add($writer.appendSharedString(cell.riches))
      xml.add("</v>")
  of wckEmpty:
    discard
  xml.add("</c>")
  writer.appendBuffer(xml)
  writer.lastColumn = column

proc writeRow*(writer: XlsxStreamingWriter, row: int,
               cells: openArray[XlsxWriteCell], options: XlsxWriteRowOptions) =
  ## Write a complete row with cells starting at column A and `options`.
  writer.beginRow(row, options)
  for i, cell in cells:
    writer.writeCell(i + 1, cell)
  writer.endRow()

proc writeRow*(writer: XlsxStreamingWriter, row: int,
               cells: openArray[XlsxWriteCell], height = 0.0) =
  ## Write a complete row with cells starting at column A.
  ## An optional positive `height` is emitted in points. Use the
  ## `XlsxWriteRowOptions` overload for hidden or outlined rows.
  writer.writeRow(row, cells, XlsxWriteRowOptions(height: height))

proc writeSharedStringsPart(writer: XlsxStreamingWriter) =
  if writer.options.compression:
    var entry = writer.zip.beginDeflatedEntry(
      "xl/sharedStrings.xml", writer.options.compressionLevel,
      writer.options.compressionBlockSize, writer.options.compressionThreads)
    try:
      entry.writeChunk(XmlHeader & "<sst xmlns=\"" & MainNamespace &
        "\" count=\"" & $writer.stringCount & "\" uniqueCount=\"" &
        $writer.stringCount & "\">")
      var file = syncio.open(writer.stringPath, fmRead)
      var buffer = newString(max(writer.options.chunkSize, 4096))
      while not endOfFile(file):
        let read = file.readBuffer(cast[pointer](buffer[0].addr), buffer.len)
        if read <= 0:
          break
        entry.writeChunk(buffer[0 ..< read])
      file.close()
      entry.writeChunk("</sst>")
      entry.finishEntry()
    except CatchableError:
      entry.abort()
      raise
  else:
    var entry = writer.zip.beginEntry("xl/sharedStrings.xml")
    entry.writeChunk(XmlHeader & "<sst xmlns=\"" & MainNamespace & "\" count=\"" &
                     $writer.stringCount & "\" uniqueCount=\"" &
                     $writer.stringCount & "\">")
    var file = syncio.open(writer.stringPath, fmRead)
    var buffer = newString(max(writer.options.chunkSize, 4096))
    while not endOfFile(file):
      let read = file.readBuffer(cast[pointer](buffer[0].addr), buffer.len)
      if read <= 0:
        break
      entry.writeChunk(buffer[0 ..< read])
    file.close()
    entry.writeChunk("</sst>")
    entry.finishEntry()
  removeFile(writer.stringPath)
  writer.stringPath = ""

proc contentTypesXml(sharedStrings, theme: bool, tableCount, chartCount: int,
                     hasComments, hasCustomProperties, hasMetadata: bool,
                     imageExtensions,
                     imageMediaTypes: openArray[string]): string =
  result = newStringOfCap(1024)
  result.add(XmlHeader)
  result.add("<Types xmlns=\"")
  result.add(ContentTypesNamespace)
  result.add("\">")
  result.add("<Default Extension=\"rels\" ContentType=\"")
  result.add(MimeRelationships)
  result.add("\"/>")
  result.add("<Default Extension=\"xml\" ContentType=\"")
  result.add(MimeXml)
  result.add("\"/>")
  if hasComments:
    result.add("<Default Extension=\"vml\" ContentType=\"")
    result.add(MimeVml)
    result.add("\"/>")
  var seenExtensions: seq[string] = @[]
  for i, extension in imageExtensions:
    var duplicate = false
    for seen in seenExtensions:
      if seen == extension:
        duplicate = true
        break
    if duplicate:
      continue
    seenExtensions.add extension
    result.add("<Default Extension=\"")
    addEscapedAttr(result, extension)
    result.add("\" ContentType=\"")
    addEscapedAttr(result, imageMediaTypes[i])
    result.add("\"/>")
  result.add("<Override PartName=\"/xl/workbook.xml\" ContentType=\"")
  result.add(MimeSheetMain)
  result.add("\"/>")
  result.add("<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"")
  result.add(MimeWorksheet)
  result.add("\"/>")
  result.add("<Override PartName=\"/xl/styles.xml\" ContentType=\"")
  result.add(MimeStyles)
  result.add("\"/>")
  if sharedStrings:
    result.add("<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"")
    result.add(MimeSharedStrings)
    result.add("\"/>")
  if theme:
    result.add("<Override PartName=\"/xl/theme/theme1.xml\" ContentType=\"")
    result.add(MimeTheme)
    result.add("\"/>")
  if imageExtensions.len > 0 or chartCount > 0:
    result.add("<Override PartName=\"/xl/drawings/drawing1.xml\" ContentType=\"")
    result.add(MimeDrawing)
    result.add("\"/>")
  for i in 0 ..< chartCount:
    result.add("<Override PartName=\"/xl/charts/chart")
    result.add($(i + 1))
    result.add(".xml\" ContentType=\"")
    result.add(MimeChart)
    result.add("\"/>")
  for i in 0 ..< tableCount:
    result.add("<Override PartName=\"/xl/tables/table")
    result.add($(i + 1))
    result.add(".xml\" ContentType=\"")
    result.add(MimeTable)
    result.add("\"/>")
  if hasComments:
    result.add("<Override PartName=\"/xl/comments1.xml\" ContentType=\"")
    result.add(MimeComments)
    result.add("\"/>")
  result.add("<Override PartName=\"/docProps/core.xml\" ContentType=\"")
  result.add(MimeCoreProperties)
  result.add("\"/>")
  result.add("<Override PartName=\"/docProps/app.xml\" ContentType=\"")
  result.add(MimeExtendedProperties)
  result.add("\"/>")
  if hasMetadata:
    result.add("<Override PartName=\"/xl/metadata.xml\" ContentType=\"")
    result.add(MimeMetadata)
    result.add("\"/>")
  if hasCustomProperties:
    result.add("<Override PartName=\"/docProps/custom.xml\" ContentType=\"")
    result.add(MimeCustomProperties)
    result.add("\"/>")
  result.add("</Types>")

proc packageRelsXml(hasCustomProperties: bool): string =
  XmlHeader & "<Relationships xmlns=\"" & RelationshipsNamespace & "\">" &
    "<Relationship Id=\"rId1\" Type=\"" & DocumentRelationships &
    "/officeDocument\" Target=\"xl/workbook.xml\"/>" &
    "<Relationship Id=\"rId2\" Type=\"" & CorePropertiesRelationship &
    "\" Target=\"docProps/core.xml\"/>" &
    "<Relationship Id=\"rId3\" Type=\"" & ExtendedPropertiesRelationship &
    "\" Target=\"docProps/app.xml\"/>" &
    (if hasCustomProperties:
      "<Relationship Id=\"rId4\" Type=\"" & CustomPropertiesRelationship &
      "\" Target=\"docProps/custom.xml\"/>" else: "") &
    "</Relationships>"

proc workbookProtectionXml(p: readerTypes.XlsxStreamWorkbookProtection): string =
  result = "<workbookProtection"
  if p.lockStructure: result.add " lockStructure=\"1\""
  if p.lockWindows: result.add " lockWindows=\"1\""
  if p.password.len > 0:
    result.add(" workbookPassword=\"")
    addEscapedAttr(result, p.password)
    result.add('"')
  if p.algorithmName.len > 0:
    result.add(" workbookAlgorithmName=\"")
    addEscapedAttr(result, p.algorithmName)
    result.add('"')
  if p.hashValue.len > 0:
    result.add(" workbookHashValue=\"")
    addEscapedAttr(result, p.hashValue)
    result.add('"')
  if p.saltValue.len > 0:
    result.add(" workbookSaltValue=\"")
    addEscapedAttr(result, p.saltValue)
    result.add('"')
  if p.spinCount > 0:
    result.add(" workbookSpinCount=\"")
    result.add($p.spinCount)
    result.add('"')
  result.add("/>")

proc workbookXml(sheetName: string,
                 names: seq[readerTypes.XlsxDefinedName],
                 protection: Option[readerTypes.XlsxStreamWorkbookProtection],
                 fullCalcOnLoad: bool): string =
  result = newStringOfCap(512)
  result.add(XmlHeader)
  result.add("<workbook xmlns=\"")
  result.add(MainNamespace)
  result.add("\" xmlns:r=\"")
  result.add(DocumentRelationships)
  result.add("\">")
  if protection.isSome:
    result.add(workbookProtectionXml(protection.get))
  result.add("<sheets><sheet name=\"")
  addEscapedAttr(result, sheetName)
  result.add("\" sheetId=\"1\" r:id=\"rId1\"/></sheets>")
  if names.len > 0:
    result.add("<definedNames>")
    for item in names:
      result.add("<definedName name=\"")
      addEscapedAttr(result, item.name)
      result.add('"')
      if item.sheetIndex >= 0:
        result.add(" localSheetId=\"")
        result.add($item.sheetIndex)
        result.add('"')
      if item.hidden:
        result.add(" hidden=\"1\"")
      result.add('>')
      addEscapedText(result, item.value)
      result.add("</definedName>")
    result.add("</definedNames>")
  if fullCalcOnLoad:
    result.add("<calcPr calcId=\"124519\" fullCalcOnLoad=\"1\"/>")
  result.add("</workbook>")

proc metadataXml(): string =
  ## Dynamic-array metadata part (`xl/metadata.xml`), matching Excel/XlsxWriter.
  result = newStringOfCap(768)
  result.add(XmlHeader)
  result.add("<metadata xmlns=\"")
  result.add(MainNamespace)
  result.add("\" xmlns:xda=\"http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray\">")
  result.add("<metadataTypes count=\"1\">")
  result.add("<metadataType name=\"XLDAPR\" minSupportedVersion=\"120000\"" &
    " copy=\"1\" pasteAll=\"1\" pasteValues=\"1\" merge=\"1\" splitFirst=\"1\"" &
    " rowColShift=\"1\" clearFormats=\"1\" clearComments=\"1\" assign=\"1\"" &
    " coerce=\"1\" cellMeta=\"1\"/>")
  result.add("</metadataTypes>")
  result.add("<futureMetadata name=\"XLDAPR\" count=\"1\"><bk><extLst>")
  result.add("<ext uri=\"{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}\">")
  result.add("<xda:dynamicArrayProperties fDynamic=\"1\" fCollapsed=\"0\"/>")
  result.add("</ext></extLst></bk></futureMetadata>")
  result.add("<cellMetadata count=\"1\"><bk><rc t=\"1\" v=\"0\"/></bk></cellMetadata>")
  result.add("</metadata>")

proc workbookRelsXml(sharedStrings, theme, metadata: bool): string =
  result = newStringOfCap(768)
  result.add(XmlHeader)
  result.add("<Relationships xmlns=\"")
  result.add(RelationshipsNamespace)
  result.add("\">")
  result.add("<Relationship Id=\"rId1\" Type=\"")
  result.add(DocumentRelationships)
  result.add("/worksheet\" Target=\"worksheets/sheet1.xml\"/>")
  result.add("<Relationship Id=\"rId2\" Type=\"")
  result.add(DocumentRelationships)
  result.add("/styles\" Target=\"styles.xml\"/>")
  if sharedStrings:
    result.add("<Relationship Id=\"rId3\" Type=\"")
    result.add(DocumentRelationships)
    result.add("/sharedStrings\" Target=\"sharedStrings.xml\"/>")
  if theme:
    result.add("<Relationship Id=\"rId4\" Type=\"")
    result.add(DocumentRelationships)
    result.add("/theme\" Target=\"theme/theme1.xml\"/>")
  if metadata:
    result.add("<Relationship Id=\"rId5\" Type=\"")
    result.add(DocumentRelationships)
    result.add("/sheetMetadata\" Target=\"metadata.xml\"/>")
  result.add("</Relationships>")

proc addCoreField(result: var string, tag, value: string) =
  if value.len == 0: return
  result.add("<")
  result.add(tag)
  result.add(">")
  addEscapedText(result, value)
  result.add("</")
  result.add(tag)
  result.add(">")

proc addCoreDateField(result: var string, tag: string, value: DateTime,
                     present: bool) =
  if not present: return
  result.add("<dcterms:")
  result.add(tag)
  result.add(" xsi:type=\"dcterms:W3CDTF\">")
  addEscapedText(result, value.utc.format("yyyy-MM-dd'T'HH:mm:ss'Z'"))
  result.add("</dcterms:")
  result.add(tag)
  result.add(">")

proc corePropertiesXml(properties: readerTypes.XlsxDocumentProperties): string =
  result = newStringOfCap(512)
  result.add(XmlHeader)
  result.add("<cp:coreProperties xmlns:cp=\"")
  result.add(CoreNamespace)
  result.add("\" xmlns:dc=\"")
  result.add(DublinCoreNamespace)
  result.add("\" xmlns:dcterms=\"")
  result.add(DublinTermsNamespace)
  result.add("\" xmlns:xsi=\"")
  result.add(SchemaInstanceNamespace)
  result.add("\">")
  result.addCoreField("dc:title", properties.title)
  result.addCoreField("dc:subject", properties.subject)
  result.addCoreField("dc:creator", properties.creator)
  result.addCoreField("cp:keywords", properties.keywords)
  result.addCoreField("dc:description", properties.description)
  result.addCoreField("cp:lastModifiedBy", properties.lastModifiedBy)
  result.addCoreDateField("created", properties.created, properties.hasCreated)
  result.addCoreDateField("modified", properties.modified, properties.hasModified)
  result.addCoreField("cp:category", properties.category)
  result.addCoreField("cp:contentStatus", properties.contentStatus)
  result.add("</cp:coreProperties>")

proc defaultCorePropertiesXml(): string =
  XmlHeader & "<cp:coreProperties xmlns:cp=\"" & CoreNamespace &
    "\" xmlns:dc=\"" & DublinCoreNamespace & "\" xmlns:dcterms=\"" &
    DublinTermsNamespace & "\" xmlns:xsi=\"" & SchemaInstanceNamespace &
    "\"><dc:creator>xlsx</dc:creator><cp:lastModifiedBy>xlsx</cp:lastModifiedBy>" &
    "</cp:coreProperties>"

proc appPropertiesXml(properties: readerTypes.XlsxDocumentProperties): string =
  result = newStringOfCap(256)
  result.add(XmlHeader)
  result.add("<Properties xmlns=\"")
  result.add(ExtendedPropertiesNamespace)
  result.add("\">")
  if properties.application.len > 0:
    result.add("<Application>")
    addEscapedText(result, properties.application)
    result.add("</Application>")
  if properties.manager.len > 0:
    result.add("<Manager>")
    addEscapedText(result, properties.manager)
    result.add("</Manager>")
  if properties.company.len > 0:
    result.add("<Company>")
    addEscapedText(result, properties.company)
    result.add("</Company>")
  result.add("</Properties>")

proc defaultAppPropertiesXml(): string =
  XmlHeader & "<Properties xmlns=\"" & ExtendedPropertiesNamespace &
    "\"><Application>xlsx</Application></Properties>"

proc customPropertiesXml(properties: readerTypes.XlsxDocumentProperties): string =
  result = newStringOfCap(512)
  result.add(XmlHeader)
  result.add("<Properties xmlns=\"")
  result.add(CustomPropertiesNamespace)
  result.add("\" xmlns:vt=\"")
  result.add(VtPropertiesNamespace)
  result.add("\">")
  for i, item in properties.custom:
    let tag = case item.kind
      of readerTypes.dpText: "lpwstr"
      of readerTypes.dpNumber: "r8"
      of readerTypes.dpBoolean: "bool"
      of readerTypes.dpDate: "date"
    result.add("<property fmtid=\"")
    result.add(CustomPropertyFormatId)
    result.add("\" pid=\"")
    result.add($(i + 2))
    result.add("\" name=\"")
    addEscapedAttr(result, item.name)
    result.add("\"><vt:")
    result.add(tag)
    result.add(">")
    addEscapedText(result, item.text)
    result.add("</vt:")
    result.add(tag)
    result.add("></property>")
  result.add("</Properties>")

proc writePackageParts(writer: XlsxStreamingWriter, theme: bool) =
  let shared = writer.options.stringMode == wsmSharedTemp
  let hasCustom = writer.hasProperties and writer.properties.custom.len > 0
  writer.zip.addEntry("[Content_Types].xml",
    contentTypesXml(shared, theme, writer.tables.len, writer.charts.len,
                    writer.comments.len > 0, hasCustom, writer.hasDynamicArrays,
                    writer.imageExtensions, writer.imageMediaTypes))
  writer.zip.addEntry("_rels/.rels", packageRelsXml(hasCustom))
  writer.zip.addEntry("xl/workbook.xml",
    workbookXml(writer.sheetName, writer.definedNames, writer.workbookProtection,
                writer.options.fullCalcOnLoad))
  writer.zip.addEntry("xl/_rels/workbook.xml.rels",
    workbookRelsXml(shared, theme, writer.hasDynamicArrays))
  if writer.hasDynamicArrays:
    writer.zip.addEntry("xl/metadata.xml", metadataXml())
  if writer.rels.len > 0:
    writer.zip.addEntry("xl/worksheets/_rels/sheet1.xml.rels",
      sheetRelsXml(writer.rels))
  if writer.comments.len > 0:
    writer.zip.addEntry("xl/comments1.xml", commentsXml(writer.comments))
    writer.zip.addEntry("xl/drawings/vmlDrawing1.vml",
      vmlDrawingXml(writer.comments))
  if writer.images.len > 0 or writer.charts.len > 0:
    writer.zip.addEntry("xl/drawings/drawing1.xml",
      chartDrawingXml(writer.charts, writer.images))
    writer.zip.addEntry("xl/drawings/_rels/drawing1.xml.rels",
      chartDrawingRelsXml(writer.images, writer.imageExtensions,
                          writer.charts.len))
  for i, image in writer.images:
    writer.zip.addEntry("xl/media/image" & $(i + 1) & "." &
      writer.imageExtensions[i], image.data)
  for i, chart in writer.charts:
    writer.zip.addEntry("xl/charts/chart" & $(i + 1) & ".xml", chartXml(chart))
  for i, table in writer.tables:
    writer.zip.addEntry("xl/tables/table" & $(i + 1) & ".xml",
      tableXml(table))
  if writer.hasProperties:
    writer.zip.addEntry("docProps/core.xml",
                        corePropertiesXml(writer.properties))
    writer.zip.addEntry("docProps/app.xml", appPropertiesXml(writer.properties))
    if hasCustom:
      writer.zip.addEntry("docProps/custom.xml",
                          customPropertiesXml(writer.properties))
  else:
    writer.zip.addEntry("docProps/core.xml", defaultCorePropertiesXml())
    writer.zip.addEntry("docProps/app.xml", defaultAppPropertiesXml())

proc close*(writer: XlsxStreamingWriter) =
  ## Finish all parts and close the generated workbook.
  ##
  ## An optional `stylesDocument` is serialized but not closed; its owner must
  ## keep it open until this call returns.
  if writer.closed:
    return
  try:
    if writer.activeRow != 0:
      writer.endRow()
    if writer.sheetDataStarted:
      writer.flushBuffer()
      writer.writeSheetChunk("</sheetData>")
    else:
      writer.appendPreSheetElements()
      writer.flushBuffer()
      writer.writeSheetChunk("<sheetData></sheetData>")
      writer.sheetDataStarted = true
    writer.flushWorksheetExtensions()
    for kind in succ(sekSheetData) .. high(XlsxSheetElementKind):
      for fragment in writer.sheetElements[kind]:
        writer.writeSheetChunk(fragment)
    writer.writeSheetChunk("</worksheet>")
    writer.finishSheetEntry()
    let document = writer.options.stylesDocument
    let themeData = if document != nil: document.themeXml() else: ""
    if document != nil:
      writer.zip.addEntry(StylesPart, document.serializeStyles())
      if themeData.len > 0:
        writer.zip.addEntry("xl/theme/theme1.xml", themeData)
    else:
      writer.registry.flush(writer.zip)
    if writer.options.stringMode == wsmSharedTemp:
      if writer.stringPath.len > 0:
        writer.stringFile.close()
        writer.writeSharedStringsPart()
    writePackageParts(writer, themeData.len > 0)
    writer.zip.close()
    writer.closed = true
  except CatchableError:
    if writer.options.compression:
      writer.deflatedSheet.abort()
    writer.zip.abort()
    if writer.stringPath.len > 0:
      try:
        writer.stringFile.close()
      except IOError:
        discard
      try:
        removeFile(writer.stringPath)
      except IOError:
        discard
      writer.stringPath = ""
    writer.closed = true
    raise
