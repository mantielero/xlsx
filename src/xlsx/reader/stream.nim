#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Streaming worksheet reader built on the OPC and XML tokenizer layers.
##
## `openReader` opens a package without loading whole worksheets into a DOM.
## `rows` yields one row at a time with typed cells, including empty
## placeholders for gaps inside and between rows. Shared strings can be kept in
## memory, decoded lazily from indexed spans, or indexed from a memory-mapped
## temporary file with `XlsxReaderOptions`. Worksheets also expose workbook and
## worksheet metadata (visibility, dimension, merges, hidden rows and columns,
## outlines, sheet views, panes, autoFilters, page settings, print areas,
## defined names, tables, legacy notes and image geometry),
## collected in bounded passes without building a worksheet DOM.

import std/[math, memfiles, options, os, strutils, tables, tempfiles, times]
when defined(xlsxProfile):
  import std/monotimes
import ../opc
import ../private/fastfloat
import ../richtext
import ../xmlio/spandom
import ../xmlio/tokenizer
import ../core/sheetprotection
import ../core/workbookprotection
import ../core/docprops
export sheetprotection, workbookprotection, docprops

when defined(xlsxProfile):
  type XlsxProfileStats* = object
    openTotalNs*: int64
    openPackageNs*: int64
    workbookParseNs*: int64
    loadStylesNs*: int64
    loadSharedStringsNs*: int64
    loadDocPropsNs*: int64
    loadMetadataNs*: int64
    loadTablesNs*: int64
    loadCommentsNs*: int64
    loadDrawingsNs*: int64
    rowsTotalNs*: int64
    rowsZipReadNs*: int64
    rowsTokenizeNs*: int64
    rowsCellBuildNs*: int64
    rowsYieldNs*: int64
    sharedStringsCount*: int64
    rowsCount*: int64
    cellsCount*: int64

  var gXlsxProfile*: XlsxProfileStats

  proc resetXlsxProfile*() =
    gXlsxProfile = XlsxProfileStats()

  template profTime*(field: untyped, body: untyped) =
    let t0 = getMonoTime()
    body
    gXlsxProfile.field += (getMonoTime() - t0).inNanoseconds

  template profTimeAccum*(accNs: var int64, body: untyped) =
    let t0 = getMonoTime()
    body
    accNs += (getMonoTime() - t0).inNanoseconds

  proc xlsxProfileReport*(): string =
    proc ms(ns: int64): string = $(ns.float / 1_000_000.0)
    result = "xlsxProfile:" &
      " openTotalMs=" & ms(gXlsxProfile.openTotalNs) &
      " openPackageMs=" & ms(gXlsxProfile.openPackageNs) &
      " workbookParseMs=" & ms(gXlsxProfile.workbookParseNs) &
      " loadStylesMs=" & ms(gXlsxProfile.loadStylesNs) &
      " loadSharedStringsMs=" & ms(gXlsxProfile.loadSharedStringsNs) &
      " loadDocPropsMs=" & ms(gXlsxProfile.loadDocPropsNs) &
      " loadMetadataMs=" & ms(gXlsxProfile.loadMetadataNs) &
      " loadTablesMs=" & ms(gXlsxProfile.loadTablesNs) &
      " loadCommentsMs=" & ms(gXlsxProfile.loadCommentsNs) &
      " loadDrawingsMs=" & ms(gXlsxProfile.loadDrawingsNs) &
      " rowsTotalMs=" & ms(gXlsxProfile.rowsTotalNs) &
      " rowsZipReadMs=" & ms(gXlsxProfile.rowsZipReadNs) &
      " rowsTokenizeMs=" & ms(gXlsxProfile.rowsTokenizeNs) &
      " rowsCellBuildMs=" & ms(gXlsxProfile.rowsCellBuildNs) &
      " rowsYieldMs=" & ms(gXlsxProfile.rowsYieldNs) &
      " sharedStringsCount=" & $gXlsxProfile.sharedStringsCount &
      " rowsCount=" & $gXlsxProfile.rowsCount &
      " cellsCount=" & $gXlsxProfile.cellsCount
else:
  template profTime*(field: untyped, body: untyped) =
    body
  template profTimeAccum*(accNs: var int64, body: untyped) =
    body

const
  MaxRows = 1_048_576
  MaxCols = 16_384
  ChunkSize = 64 * 1024

type
  XlsxSharedStringMode* = enum
    ## Storage strategy for `sharedStrings.xml`.
    ssmMemory
      ## Decode all shared strings eagerly into memory (default).
    ssmLazy
      ## Keep the part as bytes and decode each string on demand.
    ssmMmap
      ## Inflate the part to a temporary file and map it on demand.

  XlsxReaderOptions* = object
    ## Options for `openReader`.
    sharedStrings*: XlsxSharedStringMode = ssmMemory
      ## How shared strings are stored and decoded.
    tempDir*: string = ""
      ## Directory for the mmap mode's temporary file; empty means the system
      ## temporary directory.
    readSheetMetadata*: bool = true
      ## Collect worksheet metadata (dimension, columns, views, merges, filters,
      ## validations, conditional formatting, tables, comments, drawings, page
      ## settings, print settings and sparklines) during `openReader`.
      ## Set to false when only rows are consumed and metadata will not be
      ## requested later.
    deferSheetMetadata*: bool = false
      ## When `true` and `readSheetMetadata` is also `true`, `openReader`
      ## skips worksheet metadata loading but leaves it available for an
      ## explicit `loadSheetMetadata` call. `readSheetMetadata` takes precedence
      ## over `deferSheetMetadata`: if `readSheetMetadata` is `false`, metadata
      ## is not loaded and cannot be requested later.
    readImageData*: bool = false
      ## Load related image bytes into `XlsxImage.data`. Metadata is always read;
      ## bytes are opt-in so image-heavy workbooks stay bounded by default.
    readChartData*: bool = false
      ## Load raw chart XML into `XlsxChart.data`. Chart metadata is always read;
      ## keeping the XML opt-in bounds memory for chart-heavy workbooks.
    readDocumentProperties*: bool = true
      ## Read `docProps/core.xml`, `app.xml` and `custom.xml` into
      ## `XlsxReader.properties`; disable when only cell data is needed.
    password*: string = ""
      ## Password for MS-OFFCRYPTO Agile encrypted packages. Empty means no
      ## password; encrypted files without a password raise `XlsxCryptoPasswordError`.

  XlsxStreamCellType* = enum
    ## Typed value of a streamed cell.
    sctEmpty
    sctSharedString
    sctStr
    sctInlineStr
    sctBoolean
    sctError
    sctDate
    sctNumber

  XlsxStreamFormulaType* = enum
    ## Kind of formula attached to a streamed cell.
    sftNone
    sftNormal
    sftShared
    sftArray

  XlsxSheetVisibility* = enum
    ## Visibility of a worksheet in the workbook.
    svVisible
    svHidden
    svVeryHidden

  XlsxSheetMetadataState* = enum
    ## Loading state of worksheet metadata exposed by `XlsxStreamSheet`.
    xmsNotRequested
      ## Metadata was not loaded and will not be loaded automatically because
      ## `readSheetMetadata=false`.
    xmsDeferred
      ## Metadata was not loaded during `openReader`, but can be loaded later
      ## with `loadSheetMetadata`.
    xmsLoaded
      ## Metadata was loaded successfully.
    xmsError
      ## The last explicit metadata load attempt failed; the sheet keeps the
      ## previous metadata values and the load can be retried.

  XlsxCellRange* = object
    ## Rectangular A1 range with zero-based, inclusive bounds.
    reference*: string = ""
      ## Original A1 reference, possibly with absolute `$` markers.
    firstRow*: int = -1
      ## Top row.
    firstCol*: int = -1
      ## Left column.
    lastRow*: int = -1
      ## Bottom row.
    lastCol*: int = -1
      ## Right column.

  XlsxColumnRange* = object
    ## A contiguous `<col>` definition from a worksheet.
    first*: int = -1
      ## Zero-based first column.
    last*: int = -1
      ## Zero-based last column.
    hidden*: bool = false
      ## Whether the whole range is hidden.
    width*: float = -1
      ## Column width, or -1 when not specified.
    outlineLevel*: int = -1
      ## Outline level, or -1 when not specified.
    collapsed*: bool = false
      ## Whether the outline group is collapsed.

  XlsxOutlinePr* = object
    ## Typed `<sheetPr><outlinePr>` settings.
    summaryBelow*: bool = true
      ## Show outline summaries below details.
    summaryRight*: bool = true
      ## Show outline summaries to the right of details.
    applyStyles*: bool = false
      ## Apply outline styles to summary rows and columns.

  XlsxSheetFormatPr* = object
    ## Typed `<sheetFormatPr>` settings.
    defaultRowHeight*: float = -1
      ## Default row height in points, or -1 when unspecified.
    outlineLevelRow*: int = -1
      ## Maximum row outline level, or -1 when unspecified.
    outlineLevelCol*: int = -1
      ## Maximum column outline level, or -1 when unspecified.

  XlsxPrintOptions* = object
    ## Typed `<printOptions>` settings.
    headings*: bool = false
    gridLines*: bool = false
    gridLinesSet*: bool = true
    horizontalCentered*: bool = false
    verticalCentered*: bool = false

  XlsxPageMargins* = object
    ## Typed `<pageMargins>` settings in inches; -1 means unspecified.
    left*: float = -1
    right*: float = -1
    top*: float = -1
    bottom*: float = -1
    header*: float = -1
    footer*: float = -1

  XlsxOrientation* = enum
    ## Page orientation. `xoUnspecified` means the attribute was absent.
    xoUnspecified
    xoDefault
    xoPortrait
    xoLandscape

  XlsxPageOrder* = enum
    ## Order in which pages are numbered. `xpoUnspecified` means the
    ## attribute was absent.
    xpoUnspecified
    xpoDownThenOver
    xpoOverThenDown

  XlsxPageSetup* = object
    ## Typed `<pageSetup>` settings; negative integers mean unspecified.
    paperSize*: int = -1
    scale*: int = -1
    fitToWidth*: int = -1
    fitToHeight*: int = -1
    firstPageNumber*: int = -1
    horizontalDpi*: int = -1
    verticalDpi*: int = -1
    copies*: int = -1
    orientation*: XlsxOrientation = xoUnspecified
    pageOrder*: XlsxPageOrder = xpoUnspecified
    blackAndWhite*: bool = false
    draft*: bool = false
    useFirstPageNumber*: bool = false
    cellComments*: string
      ## Raw `cellComments` value, or empty when the attribute was absent.
    errors*: string
      ## Raw `errors` value, or empty when the attribute was absent.
    relationshipId*: string
      ## Opaque `r:id` pointing at printer settings, when present.

  XlsxHeaderFooter* = object
    ## Typed `<headerFooter>` settings and decoded header/footer codes.
    differentFirst*: bool = false
    differentOddEven*: bool = false
    alignWithMargins*: bool = true
    scaleWithDoc*: bool = true
    oddHeader*: string
    oddFooter*: string
    evenHeader*: string
    evenFooter*: string
    firstHeader*: string
    firstFooter*: string

  XlsxPrintArea* = object
    ## Typed view of a sheet-scoped `_xlnm.Print_Area` defined name.
    value*: string
      ## Decoded defined-name text, kept for an exact round trip.
    ranges*: seq[XlsxCellRange]
      ## Print ranges parsed from `value`.

  XlsxPrintTitles* = object
    ## Typed view of a sheet-scoped `_xlnm.Print_Titles` defined name.
    value*: string
      ## Decoded defined-name text, kept for an exact round trip.
    rows*: seq[string]
      ## Absolute whole-row references such as `$1:$1`.
    columns*: seq[string]
      ## Absolute whole-column references such as `$A:$C`.

  XlsxPaneState* = enum
    ## Value of the `<pane state>` attribute.
    xpsNone
      ## No `<pane>` element was present.
    xpsFrozen
      ## Rows and columns are frozen.
    xpsSplit
      ## The sheet is split into independently scrolling panes.
    xpsFrozenSplit
      ## A frozen split with a non-default active pane.

  XlsxPanePosition* = enum
    ## Named pane targeted by `<pane activePane>` or `<selection pane>`.
    xppTopLeft
    xppTopRight
    xppBottomLeft
    xppBottomRight

  XlsxPane* = object
    ## A `<pane>` child of `<sheetView>`.
    xSplit*: float = -1
      ## Horizontal split position, or -1 when not specified.
    ySplit*: float = -1
      ## Vertical split position, or -1 when not specified.
    topLeftCell*: string
      ## First visible cell of the active pane.
    activePane*: XlsxPanePosition = xppTopLeft
      ## Pane that is active when the sheet opens.
    state*: XlsxPaneState = xpsNone
      ## Freeze or split mode.

  XlsxSelection* = object
    ## A `<selection>` child of `<sheetView>`.
    pane*: XlsxPanePosition = xppTopLeft
      ## Pane described by this selection.
    hasPane*: bool = false
      ## Whether the `pane` attribute was present.
    activeCell*: string
      ## Active cell of the selection.
    sqref*: string
      ## Selected range.

  XlsxSheetView* = object
    ## A worksheet `<sheetView>` and its typed pane metadata.
    workbookViewId*: int = -1
      ## Index of the owning workbook view.
    showFormulas*: bool = false
    showGridLines*: bool = true
    showRowColHeaders*: bool = true
    showZeros*: bool = true
    rightToLeft*: bool = false
    tabSelected*: bool = false
    showOutlineSymbols*: bool = true
    defaultGridColor*: bool = true
    view*: string
      ## `normal`, `pageBreakPreview` or `pageLayout`; empty when unspecified.
    topLeftCell*: string
      ## Top-left visible cell of the view.
    colorId*: int = -1
    zoomScale*: int = -1
    zoomScaleNormal*: int = -1
    zoomScaleSheetLayoutView*: int = -1
    zoomScalePageLayoutView*: int = -1
    pane*: XlsxPane
      ## Empty pane when the view has no `<pane>` child.
    selections*: seq[XlsxSelection]
      ## Selections declared for this view.

  XlsxFilterOperator* = enum
    ## Operator of a `<customFilter>` record.
    xfoEqual
    xfoNotEqual
    xfoGreaterThan
    xfoLessThan
    xfoGreaterThanOrEqual
    xfoLessThanOrEqual

  XlsxCustomFilter* = object
    ## One `<customFilter>` condition.
    operator*: XlsxFilterOperator = xfoEqual
    value*: string
      ## Operand from the `val` attribute.

  XlsxFilterValues* = object
    ## Explicit values from `<filters>`.
    blank*: bool = false
      ## Whether blank cells pass the filter.
    values*: seq[string]
      ## Values from `<filter val="..."/>` children.

  XlsxCustomFilters* = object
    ## Conditions from `<customFilters>`.
    useAnd*: bool = false
      ## Whether the two conditions are joined with AND instead of OR.
    filters*: seq[XlsxCustomFilter]
      ## One or two conditions.

  XlsxFilterColumn* = object
    ## A `<filterColumn>` record within a worksheet autoFilter.
    colId*: int = -1
      ## Zero-based column offset from the first column of the filter range.
    hiddenButton*: bool = false
    showButton*: bool = true
    filters*: XlsxFilterValues
      ## Explicit filter values.
    hasFilters*: bool = false
      ## Whether a `<filters>` element was present.
    customFilters*: XlsxCustomFilters
      ## Custom comparison conditions.
    hasCustomFilters*: bool = false
      ## Whether a `<customFilters>` element was present.
    hasTop10*: bool = false
    hasDynamicFilter*: bool = false
    hasColorFilter*: bool = false
    hasIconFilter*: bool = false
    hasExtensions*: bool = false
      ## Whether a nested `<extLst>` was present.

  XlsxAutoFilter* = object
    ## A worksheet `<autoFilter>` and its typed filter columns.
    range*: XlsxCellRange
      ## Filter range.
    disableFilter*: bool = false
    columns*: seq[XlsxFilterColumn]
    hasExtensions*: bool = false
      ## Whether a sheet-level `<extLst>` was present.
    extensionXml*: string
      ## Caller-supplied raw `<extLst>` fragment for the writer; readers only
      ## report `hasExtensions` because tokens do not preserve raw markup.

  XlsxDataValidationType* = enum
    ## Value constraint of a `<dataValidation>` rule.
    xdvNone
    xdvWhole
    xdvDecimal
    xdvDate
    xdvTime
    xdvTextLength
    xdvList
    xdvCustom

  XlsxDataValidationOperator* = enum
    ## Comparison operator of a `<dataValidation>` rule.
    xdvoNone
    xdvoBetween
    xdvoNotBetween
    xdvoEqual
    xdvoNotEqual
    xdvoGreaterThan
    xdvoLessThan
    xdvoGreaterThanOrEqual
    xdvoLessThanOrEqual

  XlsxDataValidationErrorStyle* = enum
    ## Icon shown when an invalid value is entered.
    xdveStop
    xdveWarning
    xdveInformation

  XlsxDataValidation* = object
    ## A worksheet `<dataValidation>` rule.
    sqref*: string
      ## Comma-separated A1 cell ranges the rule applies to.
    kind*: XlsxDataValidationType = xdvNone
    operator*: XlsxDataValidationOperator = xdvoNone
    allowBlank*: bool = false
    showDropDown*: bool = false
      ## Raw OOXML flag; `1` suppresses the in-cell dropdown.
    showInputMessage*: bool = false
    showErrorMessage*: bool = false
    promptTitle*: string
    prompt*: string
    errorTitle*: string
    error*: string
    errorStyle*: XlsxDataValidationErrorStyle = xdveStop
    formula1*: string
      ## Decoded first formula or list literal.
    formula2*: string
      ## Decoded second formula for range operators.
    hasExtensions*: bool = false
      ## Whether a nested `<extLst>` was present in the source sheet.
    extensionXml*: string
      ## Caller-supplied raw `<extLst>` fragment for the writer; readers only
      ## report `hasExtensions` because tokens do not preserve raw markup.

  XlsxCfRuleType* = enum
    ## Kind of a `<cfRule>` record. Compatibility rule types are recognised so
    ## a sheet can be read without losing them; typed writing is added in
    ## later phases.
    xcfUnknown
    xcfCellIs
    xcfExpression
    xcfColorScale
    xcfDataBar
    xcfIconSet
    xcfTop10
    xcfAboveAverage
    xcfDuplicateValues
    xcfUniqueValues
    xcfContainsText

  XlsxCfOperator* = enum
    ## Operator of a conditional formatting comparison rule.
    xcfopNone
    xcfopBetween
    xcfopNotBetween
    xcfopEqual
    xcfopNotEqual
    xcfopGreaterThan
    xcfopLessThan
    xcfopGreaterThanOrEqual
    xcfopLessThanOrEqual
    xcfopContainsText
    xcfopNotContains
    xcfopBeginsWith
    xcfopEndsWith

  XlsxCfvoType* = enum
    ## Value source of a `<cfvo>` threshold.
    xcfvoNone
    xcfvoNum
    xcfvoPercent
    xcfvoPercentile
    xcfvoMin
    xcfvoMax
    xcfvoFormula
    xcfvoAutoMin
    xcfvoAutoMax

  XlsxCfvo* = object
    ## One threshold in a color scale, data bar or icon set.
    kind*: XlsxCfvoType = xcfvoNone
    typeText*: string
      ## Raw type used by the writer when `kind` is `xcfvoNone`.
    value*: string
      ## Decoded `val` attribute, empty for `min`, `max` and automatic types.

  XlsxCfColor* = object
    ## A color inside a conditional formatting rule.
    rgb*: string
    theme*: string
    indexed*: string
    tint*: string

  XlsxCfColorScale* = object
    ## A `<colorScale>` rule body.
    cfvos*: seq[XlsxCfvo]
    colors*: seq[XlsxCfColor]

  XlsxCfDataBar* = object
    ## A `<dataBar>` rule body.
    cfvos*: seq[XlsxCfvo]
    color*: XlsxCfColor
    showValue*: bool = true

  XlsxCfIconSet* = object
    ## An `<iconSet>` rule body.
    iconSet*: string
    showValue*: bool = true
    reverse*: bool = false
    cfvos*: seq[XlsxCfvo]

  XlsxCfRule* = object
    ## One `<cfRule>` inside a `<conditionalFormatting>` block.
    kind*: XlsxCfRuleType = xcfUnknown
    typeText*: string
      ## Raw type used by the writer when `kind` is `xcfUnknown`.
    priority*: int = -1
    dxfId*: int = -1
    operator*: XlsxCfOperator = xcfopNone
    operatorText*: string
      ## Raw operator used by the writer when `operator` is `xcfopNone`.
    text*: string
      ## Decoded `text` attribute of a text comparison rule.
    formulas*: seq[string]
      ## Decoded `<formula>` children in document order.
    stopIfTrue*: bool = false
    percent*: bool = false
      ## Raw `percent` flag of a `top10` rule.
    bottom*: bool = false
      ## Raw `bottom` flag of a `top10` rule.
    rank*: int = -1
      ## Raw `rank` of a `top10` rule.
    aboveAverage*: bool = true
      ## Raw `aboveAverage` flag; false selects below-average values.
    equalAverage*: bool = false
      ## Raw `equalAverage` flag of an `aboveAverage` rule.
    stdDev*: int = -1
      ## Raw `stdDev` value of an `aboveAverage` rule.
    colorScale*: XlsxCfColorScale
    dataBar*: XlsxCfDataBar
    iconSet*: XlsxCfIconSet
    hasExtensions*: bool = false
      ## Whether a nested `<extLst>` was present in the source sheet.
    extensionXml*: string
      ## Caller-supplied raw `<extLst>` fragment for the writer; readers only
      ## report `hasExtensions` because tokens do not preserve raw markup.

  XlsxConditionalFormatting* = object
    ## A worksheet `<conditionalFormatting>` block and its rules.
    sqref*: string
      ## Comma-separated A1 ranges the rules apply to.
    rules*: seq[XlsxCfRule]

  XlsxTableColumn* = object
    ## One `<tableColumn>` in a worksheet table.
    id*: int = -1
    name*: string
    totalsRowFunction*: string
    totalsRowLabel*: string

  XlsxTableStyleInfo* = object
    ## A `<tableStyleInfo>` record. Empty `name` means no explicit style.
    name*: string
    showFirstColumn*: bool = false
    showLastColumn*: bool = false
    showRowStripes*: bool = false
    showColumnStripes*: bool = false

  XlsxTable* = object
    ## A worksheet table read from a related `tableN.xml` part.
    id*: int = -1
    name*: string
    displayName*: string
    reference*: string
      ## Raw A1 reference of the table.
    autoFilterRef*: string
      ## Raw `<autoFilter ref>` inside the table, empty when absent.
    columns*: seq[XlsxTableColumn]
    styleInfo*: XlsxTableStyleInfo
    totalsRowShown*: bool = false
    hasExtensions*: bool = false
      ## Whether a table-level `<extLst>` was present in the source part.
    partName*: string
      ## OPC part that supplied this table.

  XlsxComment* = object
    ## One legacy note read from a related `commentsN.xml` part.
    reference*: string
      ## A1 cell reference of the anchored note.
    author*: string
      ## Author name resolved through `authorId`.
    authorId*: int = -1
      ## Zero-based index into the part's `<authors>` list.
    shapeId*: string
      ## Optional `<comment shapeId>` value.
    text*: string
      ## Decoded note text with runs concatenated.
    textXml*: string
      ## Raw `<text>` subtree from the comments part, when available.
    shapeXml*: string
      ## Raw `<v:shape>` subtree from the related VML drawing, when found.
    partName*: string
      ## OPC part that supplied this note.

  XlsxCustomPropertyType* = DocPropertyKind
  XlsxCustomProperty* = CustomProperty
  XlsxDocumentProperties* = DocProperties

  XlsxImageAnchorKind* = enum
    ## Anchor model used by a worksheet picture.
    xiakUnknown
      ## Unrecognised anchor element; raw XML is still available.
    xiakTwoCell
      ## `<xdr:twoCellAnchor>` with from and to cells.
    xiakOneCell
      ## `<xdr:oneCellAnchor>` with a from cell and an extent.
    xiakAbsolute
      ## `<xdr:absoluteAnchor>` with an absolute position and extent.

  XlsxImageAnchor* = object
    ## Geometry of one worksheet picture. All lengths are EMU units.
    kind*: XlsxImageAnchorKind
      ## Anchor model declared by the drawing.
    editAs*: string
      ## `editAs` value of a two-cell anchor.
    fromCol*: int = -1
    fromRow*: int = -1
    fromColOffset*: int64 = -1
    fromRowOffset*: int64 = -1
    toCol*: int = -1
    toRow*: int = -1
    toColOffset*: int64 = -1
    toRowOffset*: int64 = -1
    posX*: int64 = -1
    posY*: int64 = -1
    width*: int64 = -1
    height*: int64 = -1

  XlsxImage* = object
    ## One picture read from a related `drawingN.xml` part.
    id*: int = -1
      ## `cNvPr id`, or -1 when absent.
    name*: string
      ## `cNvPr name`.
    description*: string
      ## `cNvPr descr`.
    anchor*: XlsxImageAnchor
      ## Parsed anchor geometry.
    drawingPart*: string
      ## OPC part that supplied this picture.
    mediaPart*: string
      ## OPC part resolved through `a:blip r:embed`.
    mediaType*: string
      ## Content type of `mediaPart`.
    data*: string
      ## Raw image bytes when `readImageData` is enabled.
    rawXml*: string
      ## Raw anchor subtree, including unknown extensions.

  XlsxChartType* = enum
    ## Supported chart kinds reported by the typed reader.
    xctUnknown
      ## Chart kind not in the supported set; raw XML is still available.
    xctBar
      ## Bar or column chart, clustered/stacked variants included.
    xctLine
      ## Line chart.
    xctPie
      ## Pie chart.
    xctScatter
      ## Scatter (XY) chart.

  XlsxChartSeries* = object
    ## One series of a chart.
    name*: string
      ## Cached series title text, or an empty string when unavailable.
    nameRef*: string
      ## Formula of the series title reference.
    categoryRef*: string
      ## Formula of the category axis reference (`c:cat`).
    valueRef*: string
      ## Formula of the value axis reference (`c:val`).
    index*: int = -1
      ## `c:idx`, or -1 when absent.
    order*: int = -1
      ## `c:order`, or -1 when absent.

  XlsxChart* = object
    ## One chart read from a related `drawingN.xml` graphic frame.
    chartType*: XlsxChartType
      ## Chart kind derived from the plot area.
    title*: string
      ## Cached chart title text, or an empty string when unavailable.
    series*: seq[XlsxChartSeries]
      ## Series declared by the chart.
    anchor*: XlsxImageAnchor
      ## Parsed anchor geometry.
    id*: int = -1
      ## `cNvPr id`, or -1 when absent.
    name*: string
      ## `cNvPr name`.
    description*: string
      ## `cNvPr descr`.
    drawingPart*: string
      ## OPC part that supplied the graphic frame.
    chartPart*: string
      ## OPC part resolved through the drawing relationship.
    data*: string
      ## Raw chart XML when `readChartData` is enabled.
    rawXml*: string
      ## Raw anchor subtree, including unknown extensions.

  XlsxDefinedName* = object
    ## A workbook-scoped or sheet-scoped defined name.
    name*: string
      ## Defined name, including `_xlnm.` prefixes for built-in names.
    value*: string
      ## Formula or reference text.
    sheetIndex*: int = -1
      ## Zero-based owning sheet, or -1 for workbook scope.
    hidden*: bool = false
      ## Whether the name is hidden in Excel's Name Manager.

  XlsxSparklineKind* = enum
    ## Sparkline chart type from `x14:sparklineGroup/@type`.
    xskUnknown
      ## Unrecognised type; `kindText` keeps the original value.
    xskLine
      ## Line sparkline, the ECMA-376 default.
    xskColumn
      ## Column sparkline.
    xskStacked
      ## Stacked column sparkline.

  XlsxSparklineAxisKind* = enum
    ## Vertical scale mode of a sparkline group.
    xsakUnknown
      ## Unrecognised mode; the raw text is kept for writing.
    xsakIndividual
      ## Each sparkline has its own scale.
    xsakGroup
      ## All sparklines share one automatically computed scale.
    xsakCustom
      ## All sparklines share the explicit `min`/`max` scale.

  XlsxSparklineColorKind* = enum
    ## Role of a colour inside a sparkline group.
    xsckSeries
      ## Main series colour (`x14:colorSeries`).
    xsckNegative
      ## Negative-value colour (`x14:colorNegative`).
    xsckAxis
      ## Axis colour (`x14:colorAxis`).
    xsckMarkers
      ## Marker colour (`x14:colorMarkers`).
    xsckFirst
      ## First-point colour (`x14:colorFirst`).
    xsckLast
      ## Last-point colour (`x14:colorLast`).
    xsckHigh
      ## High-point colour (`x14:colorHigh`).
    xsckLow
      ## Low-point colour (`x14:colorLow`).

  XlsxSparklineColor* = object
    ## One coloured role of a sparkline group.
    kind*: XlsxSparklineColorKind
      ## Role whose colour is described.
    rgb*: string
      ## ARGB value from `rgb`, when present.
    theme*: string
      ## Theme colour index, when present.
    indexed*: string
      ## Indexed colour index, when present.
    tint*: string
      ## Colour tint, when present.

  XlsxSparkline* = object
    ## One sparkline: a source range and its destination cell.
    formula*: string
      ## Decoded `xm:f` formula text.
    location*: string
      ## Decoded `xm:sqref` destination reference.

  XlsxSparklineGroup* = object
    ## An `x14:sparklineGroup` and its sparklines.
    kind*: XlsxSparklineKind = xskLine
      ## Sparkline type.
    kindText*: string
      ## Raw `type` value; kept for unrecognised types.
    minAxis*: XlsxSparklineAxisKind = xsakIndividual
      ## Scale mode selected by `minAxisType`.
    minAxisText*: string
      ## Raw `minAxisType` value.
    maxAxis*: XlsxSparklineAxisKind = xsakGroup
      ## Scale mode selected by `maxAxisType`.
    maxAxisText*: string
      ## Raw `maxAxisType` value.
    minValue*: string
      ## Explicit lower bound for a custom axis.
    maxValue*: string
      ## Explicit upper bound for a custom axis.
    lineWeight*: float = -1
      ## `lineWeight` in points, or -1 when absent.
    emptyCells*: string
      ## Raw `displayEmptyCellsAs` value.
    displayHidden*: bool = false
      ## Whether sparklines are shown on hidden rows and columns.
    markers*: bool = false
      ## Whether markers are drawn.
    high*: bool = false
      ## Whether the high point is highlighted.
    low*: bool = false
      ## Whether the low point is highlighted.
    first*: bool = false
      ## Whether the first point is highlighted.
    last*: bool = false
      ## Whether the last point is highlighted.
    negative*: bool = false
      ## Whether negative points are highlighted.
    displayXAxis*: bool = false
      ## Whether the horizontal axis is drawn.
    rightToLeft*: bool = false
      ## Whether the series is drawn right to left.
    colors*: seq[XlsxSparklineColor]
      ## Colours declared for this group, in document order.
    sparklines*: seq[XlsxSparkline]
      ## Source ranges and destination cells in document order.

  XlsxStreamCell* = object
    ## One cell yielded by a streaming row.
    col*: int
      ## Zero-based column index.
    reference*: string
      ## A1 reference, or the generated reference when `r` is absent.
    kind*: XlsxStreamCellType
      ## Cell value type.
    value*: string
      ## Decoded value, including the cached result of a formula cell.
    formula*: string
      ## Formula text. Shared formulas are expanded for the owning cell.
    formulaType*: XlsxStreamFormulaType
      ## Whether the cell has no formula, a normal, shared or array formula.
    formulaRef*: string
      ## `ref` range of an array formula or of the owning shared formula.
    sharedIndex*: int
      ## `si` of a shared formula, or -1 when the cell has none.
    style*: int
      ## Style index, or -1 when not set.
    riches*: RichTexts
      ## Font runs of a string cell; empty for plain strings.
    date1904*: bool
      ## Date system of the workbook; used by `dateTimeValue` for serial dates.

  XlsxStreamRow* = object
    ## One streamed row. Missing columns are represented by `sctEmpty` cells.
    index*: int
      ## Zero-based row index.
    number*: int
      ## One-based Excel row number.
    cells*: seq[XlsxStreamCell]
      ## Cells from column A up to the last cell present in this row.
    hidden*: bool = false
      ## Whether the row has `hidden="1"`.
    outlineLevel*: int = -1
      ## Outline level, or -1 when not specified.
    collapsed*: bool = false
      ## Whether the outline group is collapsed.

  XlsxStreamSheetProtection* = SheetProtection
    ## Sheet protection from `<sheetProtection>` (see `xlsx/core/sheetprotection`).

  XlsxStreamWorkbookProtection* = WorkbookProtection
    ## Workbook protection from `<workbookProtection>`.

  XlsxStreamSheet* = ref object
    ## A worksheet that can be streamed.
    name*: string
    part*: string
    index*: int
      ## Zero-based position in workbook order.
    visibility*: XlsxSheetVisibility
      ## Visibility from `workbook.xml`.
    dimension*: XlsxCellRange
      ## Declared `<dimension>` range, or an empty range when absent.
    mergedCells*: seq[XlsxCellRange]
      ## Merged ranges declared after `sheetData`.
    columns*: seq[XlsxColumnRange]
      ## Column definitions from `<cols>`.
    outlinePr*: XlsxOutlinePr
      ## Worksheet outline settings from `<sheetPr>`.
    sheetFormatPr*: XlsxSheetFormatPr
      ## Default row height and outline depth from `<sheetFormatPr>`.
    views*: seq[XlsxSheetView]
      ## Worksheet views from `<sheetViews>`.
    autoFilter*: Option[XlsxAutoFilter]
      ## Worksheet autoFilter, when `<autoFilter>` declares a range.
    dataValidations*: seq[XlsxDataValidation]
      ## Data validation rules from `<dataValidations>`.
    conditionalFormatting*: seq[XlsxConditionalFormatting]
      ## Conditional formatting blocks from `<conditionalFormatting>`.
    tables*: seq[XlsxTable]
      ## Tables from the worksheet's table relationships.
    comments*: seq[XlsxComment]
      ## Legacy notes from the worksheet's comments relationships.
    images*: seq[XlsxImage]
      ## Pictures from the worksheet's drawing relationships.
    charts*: seq[XlsxChart]
      ## Charts from the worksheet's drawing relationships.
    sparklines*: seq[XlsxSparklineGroup]
      ## Sparkline groups from the worksheet's x14 extension.
    hasExtensions*: bool = false
      ## Whether a worksheet-level `<extLst>` was present in the source sheet.
    extensionXml*: string
      ## Caller-supplied raw worksheet `<extLst>` fragment for the writer.
    printOptions*: Option[XlsxPrintOptions]
      ## Worksheet print options, when `<printOptions>` is present.
    pageMargins*: Option[XlsxPageMargins]
      ## Page margins in inches, when `<pageMargins>` is present.
    pageSetup*: Option[XlsxPageSetup]
      ## Page setup settings, when `<pageSetup>` is present.
    headerFooter*: Option[XlsxHeaderFooter]
      ## Header and footer codes, when `<headerFooter>` is present.
    printArea*: Option[XlsxPrintArea]
      ## Sheet-scoped `_xlnm.Print_Area`, when present.
    printTitles*: Option[XlsxPrintTitles]
      ## Sheet-scoped `_xlnm.Print_Titles`, when present.
    protection*: Option[XlsxStreamSheetProtection]
      ## Sheet protection from `<sheetProtection>`, when present.
    metadataState: XlsxSheetMetadataState = xmsNotRequested
    reader: XlsxReader

  SharedStringSpan = tuple[start, length: int, hasRuns: bool]

  SpanIndexState = object
    start: int
    hasRuns: bool

  XlsxReader* = ref object
    ## Open streaming reader. Call `close` when finished.
    pkg: XlsxOpcPackage
    sheets: seq[XlsxStreamSheet]
    options: XlsxReaderOptions
    date1904: bool
    definedNames*: seq[XlsxDefinedName]
      ## All workbook and sheet-scoped defined names in workbook order.
    properties*: XlsxDocumentProperties
      ## Core, extended and custom document properties; empty when disabled.
    workbookProtection*: XlsxStreamWorkbookProtection
      ## Workbook protection from `<workbookProtection>`, when present.
    styleIsDate: seq[bool]
    sharedValues: seq[string]
    sharedRiches: seq[RichTexts]
    sharedData: string
    sharedSpans: seq[SharedStringSpan]
    sharedMemFile: MemFile
    hasSharedMemFile: bool
    sharedTempPath: string
    closed: bool

proc defaultReaderOptions*(): XlsxReaderOptions {.inline.} =
  ## Default options: `ssmMemory` and the system temporary directory.
  XlsxReaderOptions()

proc failStream(message: string) {.noreturn.} =
  raise newException(XlsxXmlFormatError, message)

proc sliceEquals(slice: XlsxSlice, value: string): bool {.inline.} =
  if slice.len != value.len:
    return false
  for i in 0 ..< value.len:
    if slice.data[i] != byte(value[i]):
      return false
  true

proc localIs(token: XlsxXmlToken, name: string): bool {.inline.} =
  sliceEquals(token.localName, name)

proc attrSlice(token: XlsxXmlToken, name: string): XlsxSlice =
  for attr in token.attrs:
    if sliceEquals(attr.localName, name):
      return attr.value
  result.data = nil
  result.len = 0

proc hasAttr(token: XlsxXmlToken, name: string): bool =
  for attr in token.attrs:
    if sliceEquals(attr.localName, name):
      return true
  false

proc attrString(token: XlsxXmlToken, name: string): string =
  let slice = token.attrSlice(name)
  if slice.len == 0: "" else: slice.sliceString

proc addSlice(dest: var string, slice: XlsxSlice) {.inline.} =
  if slice.len <= 0: return
  let start = dest.len
  dest.setLen(start + slice.len)
  copyMem(dest[start].addr, slice.data, slice.len)

proc parseIntSlice(slice: XlsxSlice, name: string): int =
  if slice.len == 0:
    failStream("invalid integer attribute " & name & ": ")
  var i = 0
  var sign = 1
  if slice.data[0] == byte('-'):
    sign = -1
    i = 1
  elif slice.data[0] == byte('+'):
    i = 1
  if i >= slice.len:
    failStream("invalid integer attribute " & name & ": " & slice.sliceString)
  var n: int64 = 0
  while i < slice.len:
    let b = slice.data[i]
    if b < byte('0') or b > byte('9'):
      failStream("invalid integer attribute " & name & ": " & slice.sliceString)
    n = n * 10 + int64(b - byte('0'))
    inc i
  result = int(n) * sign

proc attrInt(token: XlsxXmlToken, name: string, default: int): int =
  let slice = token.attrSlice(name)
  if slice.len == 0:
    return default
  parseIntSlice(slice, name)

proc attrBool(token: XlsxXmlToken, name: string, default: bool): bool =
  let value = token.attrString(name).toLowerAscii
  if value.len == 0:
    return default
  case value
  of "1", "true": true
  of "0", "false": false
  else: failStream("invalid boolean attribute " & name & ": " & value)

proc attrFloat(token: XlsxXmlToken, name: string, default: float): float =
  let value = token.attrString(name)
  if value.len == 0:
    return default
  try:
    parseFloatFast(value)
  except ValueError:
    failStream("invalid float attribute " & name & ": " & value)

proc parsePanePosition(value, part: string): XlsxPanePosition =
  case value.toLowerAscii
  of "", "topleft": xppTopLeft
  of "topright": xppTopRight
  of "bottomleft": xppBottomLeft
  of "bottomright": xppBottomRight
  else: failStream("invalid pane position in " & part & ": " & value)

proc parsePaneState(value, part: string): XlsxPaneState =
  case value.toLowerAscii
  of "", "none": xpsNone
  of "frozen": xpsFrozen
  of "split": xpsSplit
  of "frozensplit": xpsFrozenSplit
  else: failStream("invalid pane state in " & part & ": " & value)

proc parseSheetView(token: XlsxXmlToken): XlsxSheetView =
  result = XlsxSheetView(
    workbookViewId: token.attrInt("workbookViewId", -1),
    showFormulas: token.attrBool("showFormulas", false),
    showGridLines: token.attrBool("showGridLines", true),
    showRowColHeaders: token.attrBool("showRowColHeaders", true),
    showZeros: token.attrBool("showZeros", true),
    rightToLeft: token.attrBool("rightToLeft", false),
    tabSelected: token.attrBool("tabSelected", false),
    showOutlineSymbols: token.attrBool("showOutlineSymbols", true),
    defaultGridColor: token.attrBool("defaultGridColor", true),
    view: token.attrString("view"),
    topLeftCell: token.attrString("topLeftCell"),
    colorId: token.attrInt("colorId", -1),
    zoomScale: token.attrInt("zoomScale", -1),
    zoomScaleNormal: token.attrInt("zoomScaleNormal", -1),
    zoomScaleSheetLayoutView: token.attrInt("zoomScaleSheetLayoutView", -1),
    zoomScalePageLayoutView: token.attrInt("zoomScalePageLayoutView", -1))

proc parsePane(token: XlsxXmlToken, part: string): XlsxPane =
  result = XlsxPane(
    xSplit: token.attrFloat("xSplit", -1),
    ySplit: token.attrFloat("ySplit", -1),
    topLeftCell: token.attrString("topLeftCell"),
    activePane: parsePanePosition(token.attrString("activePane"), part),
    state: parsePaneState(token.attrString("state"), part))

proc parseSelection(token: XlsxXmlToken, part: string): XlsxSelection =
  let paneText = token.attrString("pane")
  result = XlsxSelection(
    pane: parsePanePosition(paneText, part),
    hasPane: paneText.len > 0,
    activeCell: token.attrString("activeCell"),
    sqref: token.attrString("sqref"))

proc `$`*(kind: XlsxStreamCellType): string =
  ## XML type code: `s`, `str`, `inlineStr`, `b`, `e`, `d`, `n` or the empty
  ## string for a gap cell.
  case kind
  of sctEmpty: ""
  of sctSharedString: "s"
  of sctStr: "str"
  of sctInlineStr: "inlineStr"
  of sctBoolean: "b"
  of sctError: "e"
  of sctDate: "d"
  of sctNumber: "n"

proc `$`*(kind: XlsxStreamFormulaType): string =
  ## XML formula type code: empty, `normal`, `shared` or `array`.
  case kind
  of sftNone: ""
  of sftNormal: "normal"
  of sftShared: "shared"
  of sftArray: "array"

proc `$`*(visibility: XlsxSheetVisibility): string =
  ## XML sheet state: `visible`, `hidden` or `veryHidden`.
  case visibility
  of svVisible: "visible"
  of svHidden: "hidden"
  of svVeryHidden: "veryHidden"

proc isHidden*(sheet: XlsxStreamSheet): bool {.inline.} =
  ## Whether the worksheet is hidden or very hidden.
  sheet.visibility != svVisible

proc isHidden*(row: XlsxStreamRow): bool {.inline.} =
  ## Whether the row has `hidden="1"`.
  row.hidden

proc isHidden*(sheet: XlsxStreamSheet, col: int): bool =
  ## Whether `col` falls inside a hidden `<col>` range. Later ranges override
  ## earlier ones, as in the worksheet schema.
  if col < 0 or col >= MaxCols:
    failStream("column index outside Excel limits: " & $col)
  for span in sheet.columns:
    if col >= span.first and col <= span.last:
      result = span.hidden

proc isColumnHidden*(sheet: XlsxStreamSheet, col: int): bool {.inline.} =
  ## Alias for `sheet.isHidden(col)`.
  sheet.isHidden(col)

proc isEmpty*(cell: XlsxStreamCell): bool {.inline.} =
  ## Whether `cell` is an empty placeholder.
  cell.kind == sctEmpty

proc hasFormula*(cell: XlsxStreamCell): bool {.inline.} =
  ## Whether the cell contains a formula, even when its source text is empty.
  cell.formulaType != sftNone

proc cachedValue*(cell: XlsxStreamCell): string {.inline.} =
  ## Cached result text of a formula cell; empty when no `<v>` was present.
  cell.value

proc textValue*(cell: XlsxStreamCell): string {.inline.} =
  ## The decoded cell text.
  cell.value

proc numberValue*(cell: XlsxStreamCell): float =
  ## Parse a numeric cell value.
  try:
    parseFloatFast(cell.value)
  except ValueError:
    failStream("invalid number in cell " & cell.reference & ": " & cell.value)

proc boolValue*(cell: XlsxStreamCell): bool =
  ## Interpret a boolean cell value (`1`/`0` or `TRUE`/`FALSE`).
  case cell.value.toUpperAscii
  of "1", "TRUE": true
  of "0", "FALSE", "": false
  else: failStream("invalid boolean in cell " & cell.reference & ": " & cell.value)

proc parseCellRefSlice(slice: XlsxSlice): tuple[row, col: int] =
  var i = 0
  if i < slice.len and slice.data[i] == byte('$'): inc i
  var col = 0
  while i < slice.len:
    let c = char(slice.data[i])
    let digit =
      if c >= 'A' and c <= 'Z': ord(c) - ord('A') + 1
      elif c >= 'a' and c <= 'z': ord(c) - ord('a') + 1
      else: break
    col = col * 26 + digit
    inc i
  if col == 0 or i >= slice.len:
    failStream("invalid cell reference: " & slice.sliceString)
  if slice.data[i] == byte('$'): inc i
  if i >= slice.len:
    failStream("invalid cell reference: " & slice.sliceString)
  var row = 0
  while i < slice.len:
    let b = slice.data[i]
    if b < byte('0') or b > byte('9'):
      failStream("invalid cell reference: " & slice.sliceString)
    row = row * 10 + int(b - byte('0'))
    inc i
  result.row = row - 1
  result.col = col - 1
  if result.row < 0 or result.row >= MaxRows or
     result.col < 0 or result.col >= MaxCols:
    failStream("cell reference outside Excel limits: " & slice.sliceString)

proc parseCellRef(value: string): tuple[row, col: int] =
  if value.len == 0:
    failStream("invalid cell reference: " & value)
  var tmp = value
  let slice = XlsxSlice(data: cast[ptr UncheckedArray[byte]](addr tmp[0]), len: tmp.len)
  parseCellRefSlice(slice)

proc parseCellRange(value: string): XlsxCellRange =
  ## Parse an A1 cell reference or range into normalized zero-based bounds.
  let colon = value.find(':')
  if colon < 0:
    let cell = parseCellRef(value)
    return XlsxCellRange(reference: value, firstRow: cell.row, firstCol: cell.col,
                       lastRow: cell.row, lastCol: cell.col)
  let
    first = parseCellRef(value[0 ..< colon])
    last = parseCellRef(value[colon + 1 .. ^1])
  result = XlsxCellRange(
    reference: value,
    firstRow: min(first.row, last.row),
    firstCol: min(first.col, last.col),
    lastRow: max(first.row, last.row),
    lastCol: max(first.col, last.col)
  )

proc splitDefinedValue(value: string): seq[string] =
  ## Split a defined-name value on commas outside quoted sheet names.
  var
    quoted = false
    segmentStart = 0
    index = 0
  while index < value.len:
    let character = value[index]
    if character == '\'':
      if quoted and index + 1 < value.len and value[index + 1] == '\'':
        inc index
      else:
        quoted = not quoted
    elif character == ',' and not quoted:
      result.add(value[segmentStart ..< index].strip)
      segmentStart = index + 1
    inc index
  result.add(value[segmentStart .. ^1].strip)

proc stripSheetQualifier(value: string): string =
  let separator = value.rfind('!')
  if separator <= 0:
    failStream("print setting without a sheet qualifier: " & value)
  result = value[separator + 1 .. ^1].strip
  if result.len == 0:
    failStream("print setting without a reference: " & value)

proc parsePrintArea(value: string): XlsxPrintArea =
  result.value = value
  for part in splitDefinedValue(value):
    if part.len > 0:
      result.ranges.add parseCellRange(stripSheetQualifier(part))

proc parsePrintTitles(value: string): XlsxPrintTitles =
  result.value = value
  for part in splitDefinedValue(value):
    if part.len == 0:
      continue
    let reference = stripSheetQualifier(part)
    if reference.len > 1 and reference[0] == '$':
      case reference[1]
      of '0' .. '9': result.rows.add reference
      of 'A' .. 'Z', 'a' .. 'z': result.columns.add reference
      else: failStream("invalid print title reference: " & reference)
    else:
      failStream("print titles need absolute references: " & reference)

proc attachPrintSettings(reader: XlsxReader) =
  ## Expose sheet-scoped print names as typed worksheet views.
  for item in reader.definedNames:
    if item.sheetIndex < 0 or item.sheetIndex >= reader.sheets.len:
      continue
    let sheet = reader.sheets[item.sheetIndex]
    case item.name
    of "_xlnm.Print_Area": sheet.printArea = some(parsePrintArea(item.value))
    of "_xlnm.Print_Titles": sheet.printTitles = some(parsePrintTitles(item.value))
    else: discard

proc parseOutlinePr(token: XlsxXmlToken): XlsxOutlinePr =
  result.summaryBelow = token.attrBool("summaryBelow", true)
  result.summaryRight = token.attrBool("summaryRight", true)
  result.applyStyles = token.attrBool("applyStyles", false)

proc parseSheetFormatPr(token: XlsxXmlToken, part: string): XlsxSheetFormatPr =
  let height = token.attrString("defaultRowHeight")
  if height.len > 0:
    try:
      result.defaultRowHeight = parseFloatFast(height)
    except ValueError:
      failStream("invalid default row height in " & part & ": " & height)
  result.outlineLevelRow = token.attrInt("outlineLevelRow", -1)
  result.outlineLevelCol = token.attrInt("outlineLevelCol", -1)

proc parseOrientation(value, part: string): XlsxOrientation =
  case value.toLowerAscii
  of "": xoUnspecified
  of "default": xoDefault
  of "portrait": xoPortrait
  of "landscape": xoLandscape
  else: failStream("invalid page orientation in " & part & ": " & value)

proc parsePageOrder(value, part: string): XlsxPageOrder =
  case value.toLowerAscii
  of "": xpoUnspecified
  of "downthenover": xpoDownThenOver
  of "overthendown": xpoOverThenDown
  else: failStream("invalid page order in " & part & ": " & value)

proc parsePrintOptions(token: XlsxXmlToken): XlsxPrintOptions =
  result.headings = token.attrBool("headings", false)
  result.gridLines = token.attrBool("gridLines", false)
  result.gridLinesSet = token.attrBool("gridLinesSet", true)
  result.horizontalCentered = token.attrBool("horizontalCentered", false)
  result.verticalCentered = token.attrBool("verticalCentered", false)

proc parsePageMargins(token: XlsxXmlToken): XlsxPageMargins =
  result.left = token.attrFloat("left", -1)
  result.right = token.attrFloat("right", -1)
  result.top = token.attrFloat("top", -1)
  result.bottom = token.attrFloat("bottom", -1)
  result.header = token.attrFloat("header", -1)
  result.footer = token.attrFloat("footer", -1)

proc parsePageSetup(token: XlsxXmlToken, part: string): XlsxPageSetup =
  result.paperSize = token.attrInt("paperSize", -1)
  result.scale = token.attrInt("scale", -1)
  result.fitToWidth = token.attrInt("fitToWidth", -1)
  result.fitToHeight = token.attrInt("fitToHeight", -1)
  result.firstPageNumber = token.attrInt("firstPageNumber", -1)
  result.horizontalDpi = token.attrInt("horizontalDpi", -1)
  result.verticalDpi = token.attrInt("verticalDpi", -1)
  result.copies = token.attrInt("copies", -1)
  result.orientation = parseOrientation(token.attrString("orientation"), part)
  result.pageOrder = parsePageOrder(token.attrString("pageOrder"), part)
  result.blackAndWhite = token.attrBool("blackAndWhite", false)
  result.draft = token.attrBool("draft", false)
  result.useFirstPageNumber = token.attrBool("useFirstPageNumber", false)
  result.cellComments = token.attrString("cellComments")
  result.errors = token.attrString("errors")
  result.relationshipId = token.attrString("id")

proc parseHeaderFooter(token: XlsxXmlToken): XlsxHeaderFooter =
  result.differentFirst = token.attrBool("differentFirst", false)
  result.differentOddEven = token.attrBool("differentOddEven", false)
  result.alignWithMargins = token.attrBool("alignWithMargins", true)
  result.scaleWithDoc = token.attrBool("scaleWithDoc", true)

proc parseFilterOperator(value, part: string): XlsxFilterOperator =
  case value.toLowerAscii
  of "equal": xfoEqual
  of "notequal": xfoNotEqual
  of "greaterthan": xfoGreaterThan
  of "lessthan": xfoLessThan
  of "greaterthanorequal": xfoGreaterThanOrEqual
  of "lessthanorequal": xfoLessThanOrEqual
  else: failStream("invalid filter operator in " & part & ": " & value)

proc parseAutoFilter(token: XlsxXmlToken, part: string): XlsxAutoFilter =
  result.disableFilter = token.attrBool("disableFilter", false)
  let reference = token.attrString("ref")
  if reference.len > 0:
    result.range = parseCellRange(reference)
  else:
    failStream("autoFilter without a ref in " & part)

proc parseFilterColumn(token: XlsxXmlToken, part: string): XlsxFilterColumn =
  result.colId = token.attrInt("colId", -1)
  if result.colId < 0 or result.colId >= MaxCols:
    failStream("invalid filter column in " & part & ": " & $result.colId)
  result.hiddenButton = token.attrBool("hiddenButton", false)
  result.showButton = token.attrBool("showButton", true)

proc parseValidationType(value, part: string): XlsxDataValidationType =
  case value.toLowerAscii
  of "", "none": xdvNone
  of "whole": xdvWhole
  of "decimal": xdvDecimal
  of "date": xdvDate
  of "time": xdvTime
  of "textlength": xdvTextLength
  of "list": xdvList
  of "custom": xdvCustom
  else: failStream("invalid data validation type in " & part & ": " & value)

proc parseValidationOperator(value, part: string): XlsxDataValidationOperator =
  case value.toLowerAscii
  of "": xdvoNone
  of "between": xdvoBetween
  of "notbetween": xdvoNotBetween
  of "equal": xdvoEqual
  of "notequal": xdvoNotEqual
  of "greaterthan": xdvoGreaterThan
  of "lessthan": xdvoLessThan
  of "greaterthanorequal": xdvoGreaterThanOrEqual
  of "lessthanorequal": xdvoLessThanOrEqual
  else: failStream("invalid data validation operator in " & part & ": " & value)

proc parseValidationErrorStyle(value, part: string): XlsxDataValidationErrorStyle =
  case value.toLowerAscii
  of "", "stop": xdveStop
  of "warning": xdveWarning
  of "information": xdveInformation
  else: failStream("invalid data validation error style in " & part & ": " & value)

proc parseDataValidation(token: XlsxXmlToken, part: string): XlsxDataValidation =
  result.sqref = token.attrString("sqref")
  if result.sqref.len == 0:
    failStream("dataValidation without sqref in " & part)
  var found = false
  for segment in result.sqref.split(','):
    let reference = segment.strip
    if reference.len == 0:
      failStream("empty data validation range in " & part)
    discard parseCellRange(reference)
    found = true
  if not found:
    failStream("dataValidation without sqref in " & part)
  result.kind = parseValidationType(token.attrString("type"), part)
  result.operator = parseValidationOperator(token.attrString("operator"), part)
  result.allowBlank = token.attrBool("allowBlank", false)
  result.showDropDown = token.attrBool("showDropDown", false)
  result.showInputMessage = token.attrBool("showInputMessage", false)
  result.showErrorMessage = token.attrBool("showErrorMessage", false)
  result.promptTitle = token.attrString("promptTitle")
  result.prompt = token.attrString("prompt")
  result.errorTitle = token.attrString("errorTitle")
  result.error = token.attrString("error")
  result.errorStyle = parseValidationErrorStyle(token.attrString("errorStyle"), part)

proc parseCfRuleType(value, part: string, raw: var string): XlsxCfRuleType =
  if value.len == 0:
    failStream("cfRule without type in " & part)
  case value.toLowerAscii
  of "cellis": xcfCellIs
  of "expression": xcfExpression
  of "colorscale": xcfColorScale
  of "databar": xcfDataBar
  of "iconset": xcfIconSet
  of "top10": xcfTop10
  of "aboveaverage": xcfAboveAverage
  of "duplicatevalues": xcfDuplicateValues
  of "uniquevalues": xcfUniqueValues
  of "containstext": xcfContainsText
  else:
    raw = value
    xcfUnknown

proc parseCfOperator(value: string, raw: var string): XlsxCfOperator =
  case value.toLowerAscii
  of "": xcfopNone
  of "between": xcfopBetween
  of "notbetween": xcfopNotBetween
  of "equal": xcfopEqual
  of "notequal": xcfopNotEqual
  of "greaterthan": xcfopGreaterThan
  of "lessthan": xcfopLessThan
  of "greaterthanorequal": xcfopGreaterThanOrEqual
  of "lessthanorequal": xcfopLessThanOrEqual
  of "containstext": xcfopContainsText
  of "notcontains": xcfopNotContains
  of "beginswith": xcfopBeginsWith
  of "endswith": xcfopEndsWith
  else:
    raw = value
    xcfopNone

proc parseCfvoType(value: string, raw: var string): XlsxCfvoType =
  case value.toLowerAscii
  of "": xcfvoNone
  of "num": xcfvoNum
  of "percent": xcfvoPercent
  of "percentile": xcfvoPercentile
  of "min": xcfvoMin
  of "max": xcfvoMax
  of "formula": xcfvoFormula
  of "automin": xcfvoAutoMin
  of "automax": xcfvoAutoMax
  else:
    raw = value
    xcfvoNone

proc parseCfvo(token: XlsxXmlToken): XlsxCfvo =
  result.kind = parseCfvoType(token.attrString("type"), result.typeText)
  result.value = token.attrString("val")

proc parseCfColor(token: XlsxXmlToken): XlsxCfColor =
  result.rgb = token.attrString("rgb")
  result.theme = token.attrString("theme")
  result.indexed = token.attrString("indexed")
  result.tint = token.attrString("tint")

proc parseSparklineKind(value: string, raw: var string): XlsxSparklineKind =
  raw = value
  case value.toLowerAscii
  of "", "line": xskLine
  of "column": xskColumn
  of "stacked": xskStacked
  else: xskUnknown

proc parseSparklineAxis(value: string, raw: var string,
                        default: XlsxSparklineAxisKind): XlsxSparklineAxisKind =
  raw = value
  if value.len == 0:
    return default
  case value.toLowerAscii
  of "individual": xsakIndividual
  of "group": xsakGroup
  of "custom": xsakCustom
  else: xsakUnknown

proc parseSparklineGroup(token: XlsxXmlToken): XlsxSparklineGroup =
  result.kind = parseSparklineKind(token.attrString("type"), result.kindText)
  result.minAxis = parseSparklineAxis(token.attrString("minAxisType"),
                                      result.minAxisText, xsakIndividual)
  result.maxAxis = parseSparklineAxis(token.attrString("maxAxisType"),
                                      result.maxAxisText, xsakGroup)
  result.minValue = token.attrString("min")
  result.maxValue = token.attrString("max")
  result.lineWeight = token.attrFloat("lineWeight", -1)
  result.emptyCells = token.attrString("displayEmptyCellsAs")
  result.displayHidden = token.attrBool("displayHidden", false)
  result.markers = token.attrBool("markers", false)
  result.high = token.attrBool("high", false)
  result.low = token.attrBool("low", false)
  result.first = token.attrBool("first", false)
  result.last = token.attrBool("last", false)
  result.negative = token.attrBool("negative", false)
  result.displayXAxis = token.attrBool("displayXAxis", false)
  result.rightToLeft = token.attrBool("rightToLeft", false)

proc parseSparklineColor(token: XlsxXmlToken,
                         kind: XlsxSparklineColorKind): XlsxSparklineColor =
  result.kind = kind
  let color = parseCfColor(token)
  result.rgb = color.rgb
  result.theme = color.theme
  result.indexed = color.indexed
  result.tint = color.tint

proc parseCfRule(token: XlsxXmlToken, part: string): XlsxCfRule =
  result.kind = parseCfRuleType(token.attrString("type"), part, result.typeText)
  result.priority = token.attrInt("priority", -1)
  result.dxfId = token.attrInt("dxfId", -1)
  result.operator = parseCfOperator(token.attrString("operator"),
                                    result.operatorText)
  result.text = token.attrString("text")
  result.stopIfTrue = token.attrBool("stopIfTrue", false)
  result.percent = token.attrBool("percent", false)
  result.bottom = token.attrBool("bottom", false)
  result.rank = token.attrInt("rank", -1)
  result.aboveAverage = token.attrBool("aboveAverage", true)
  result.equalAverage = token.attrBool("equalAverage", false)
  result.stdDev = token.attrInt("stdDev", -1)

proc parseCfDataBar(token: XlsxXmlToken): XlsxCfDataBar =
  result.showValue = token.attrBool("showValue", true)

proc parseCfIconSet(token: XlsxXmlToken): XlsxCfIconSet =
  result.iconSet = token.attrString("iconSet")
  result.showValue = token.attrBool("showValue", true)
  result.reverse = token.attrBool("reverse", false)

proc mergedRangeAt*(sheet: XlsxStreamSheet, reference: string): XlsxCellRange =
  ## First merged range that contains `reference`, or an empty range.
  let cell = parseCellRef(reference)
  for span in sheet.mergedCells:
    if cell.row >= span.firstRow and cell.row <= span.lastRow and
       cell.col >= span.firstCol and cell.col <= span.lastCol:
      return span

proc colLetters(col: int): string =
  if col < 0 or col >= MaxCols:
    failStream("column index outside Excel limits: " & $col)
  var value = col + 1
  while value > 0:
    dec value
    result.insert($char(ord('A') + value mod 26), 0)
    value = value div 26

proc cellRef(row, col: int): string =
  colLetters(col) & $(row + 1)

proc isFormulaLetter(c: char): bool {.inline.} =
  (c >= 'A' and c <= 'Z') or (c >= 'a' and c <= 'z')

proc isFormulaDigit(c: char): bool {.inline.} =
  c >= '0' and c <= '9'

proc isFormulaNameChar(c: char): bool {.inline.} =
  isFormulaLetter(c) or isFormulaDigit(c) or c == '_' or c == '.'

proc translateRefToken(token: string, rowDelta, colDelta: int): string =
  ## Shift one A1 reference token, preserving absolute `$` markers and the
  ## letter case used by the original formula.
  var i = 0
  let absoluteCol = i < token.len and token[i] == '$'
  if absoluteCol: inc i
  let colStart = i
  while i < token.len and isFormulaLetter(token[i]): inc i
  let colEnd = i
  if colEnd == colStart: return token
  let absoluteRow = i < token.len and token[i] == '$'
  if absoluteRow: inc i
  let rowStart = i
  while i < token.len and isFormulaDigit(token[i]): inc i
  if rowStart == i or i != token.len or i - rowStart > 7: return token

  var
    col = 0
    lower = true
  for c in token[colStart ..< colEnd]:
    let digit =
      if c >= 'A' and c <= 'Z':
        lower = false
        ord(c) - ord('A') + 1
      else: ord(c) - ord('a') + 1
    col = col * 26 + digit
  let row = parseInt(token[rowStart .. ^1])
  if col < 1 or col > MaxCols or row < 1 or row > MaxRows:
    return token

  var newCol = col
  var newRow = row
  if not absoluteCol: inc(newCol, colDelta)
  if not absoluteRow: inc(newRow, rowDelta)
  if newCol < 1 or newCol > MaxCols or newRow < 1 or newRow > MaxRows:
    failStream("shared formula reference outside Excel limits: " & token)
  var letters = colLetters(newCol - 1)
  if lower:
    for c in letters.mitems:
      c = char(ord(c) + ord('a') - ord('A'))
  result = (if absoluteCol: "$" else: "") & letters &
           (if absoluteRow: "$" else: "") & $newRow

proc formulaOriginRef(rangeRef: string): string =
  ## Top-left cell of a formula `ref` range; a plain reference is returned as is.
  let colon = rangeRef.find(':')
  result = if colon < 0: rangeRef else: rangeRef[0 ..< colon]
  discard parseCellRef(result)

proc translateSharedFormula(formula, masterRef, targetRef: string): string =
  ## Expand a shared formula by translating relative references from the
  ## master cell to `targetRef`. Strings, quoted sheet names, function names,
  ## defined names and bracketed structured references are left verbatim.
  let master = parseCellRef(formulaOriginRef(masterRef))
  let target = parseCellRef(targetRef)
  let rowDelta = target.row - master.row
  let colDelta = target.col - master.col
  if rowDelta == 0 and colDelta == 0:
    return formula

  var i = 0
  while i < formula.len:
    let c = formula[i]
    if c == '"' or c == '\'':
      result.add c
      inc i
      while i < formula.len:
        result.add formula[i]
        if formula[i] == c:
          inc i
          if i < formula.len and formula[i] == c:
            result.add formula[i]
            inc i
            continue
          break
        inc i
      continue
    if c == '[':
      var depth = 0
      while i < formula.len:
        let bracket = formula[i]
        result.add bracket
        inc i
        if bracket == '[':
          inc depth
        elif bracket == ']':
          dec depth
          if depth == 0: break
      continue

    if isFormulaLetter(c) or c == '$':
      let start = i
      var j = i
      if j < formula.len and formula[j] == '$': inc j
      let colStart = j
      while j < formula.len and isFormulaLetter(formula[j]): inc j
      if j > colStart:
        if j < formula.len and formula[j] == '$': inc j
        let rowStart = j
        while j < formula.len and isFormulaDigit(formula[j]): inc j
        if j > rowStart:
          let token = formula[start ..< j]
          let prevOk = start == 0 or not isFormulaNameChar(formula[start - 1])
          let nextOk = j == formula.len or not isFormulaNameChar(formula[j])
          let skip = j < formula.len and formula[j] in {'!', '[', '('}
          if prevOk and nextOk and not skip:
            result.add translateRefToken(token, rowDelta, colDelta)
            i = j
            continue
    result.add c
    inc i

proc cell*(row: XlsxStreamRow, col: int): XlsxStreamCell =
  ## Return `col` from the row or an empty placeholder when it is a gap.
  if col >= 0 and col < row.cells.len:
    row.cells[col]
  elif col >= 0 and col < MaxCols:
    XlsxStreamCell(col: col, reference: cellRef(row.index, col),
                 kind: sctEmpty, style: -1, sharedIndex: -1)
  else:
    XlsxStreamCell(col: col, style: -1, sharedIndex: -1)

proc cell*(row: XlsxStreamRow, reference: string): XlsxStreamCell =
  ## Return the cell named by an A1 reference.
  let rc = parseCellRef(reference)
  if rc.row == row.index:
    row.cell(rc.col)
  else:
    XlsxStreamCell(col: rc.col, reference: reference, kind: sctEmpty,
                 style: -1, sharedIndex: -1)

proc parseCellKindSlice(slice: XlsxSlice): XlsxStreamCellType =
  if slice.len == 0: return sctNumber
  case slice.len
  of 1:
    case char(slice.data[0])
    of 'n', 'N': return sctNumber
    of 's', 'S': return sctSharedString
    of 'b', 'B': return sctBoolean
    of 'e', 'E': return sctError
    of 'd', 'D': return sctDate
    else: discard
  of 3:
    let a = toLowerAscii(char(slice.data[0]))
    let b = toLowerAscii(char(slice.data[1]))
    let c = toLowerAscii(char(slice.data[2]))
    if a == 's' and b == 't' and c == 'r': return sctStr
  of 9:
    var ok = true
    let expected = "inlinestr"
    for i in 0 ..< 9:
      if toLowerAscii(char(slice.data[i])) != expected[i]:
        ok = false; break
    if ok: return sctInlineStr
  else: discard
  failStream("unsupported cell type: " & slice.sliceString)

proc parseCellKind(value: string): XlsxStreamCellType =
  if value.len == 0: return sctNumber
  case value
  of "n": sctNumber
  of "s": sctSharedString
  of "str": sctStr
  of "inlineStr": sctInlineStr
  of "b": sctBoolean
  of "e": sctError
  of "d": sctDate
  else: failStream("unsupported cell type: " & value)

proc isDateFormatCode(code: string): bool =
  ## Heuristic used by readers to distinguish date/time formats from numbers.
  ## Quoted literals and bracket sections such as `[Red]` or `[$-409]` are
  ## ignored; escaped characters are skipped.
  var i = 0
  var quoted = false
  while i < code.len:
    let c = code[i]
    if c == '"':
      quoted = not quoted
      inc i
      continue
    if quoted:
      inc i
      continue
    if c == '\\':
      inc i, 2
      continue
    if c == '[':
      let close = code.find(']', i)
      if close < 0:
        break
      if close > i + 1 and code[i + 1] in {'h', 'H', 'm', 'M', 's', 'S'}:
        return true
      i = close + 1
      continue
    if c in {'d', 'D', 'y', 'Y', 'h', 'H', 's', 'S', 'm', 'M'}:
      return true
    inc i
  false

proc parseIsoDateTime(value: string): DateTime =
  var
    text = value
    zoneSeconds = 0
    zonePos = -1
  if text.len > 10:
    for i in 10 ..< text.len:
      if text[i] in {'Z', 'z', '+', '-'}:
        zonePos = i
        break
  if zonePos >= 0:
    let marker = text[zonePos]
    let suffix = text[zonePos .. ^1]
    text = text[0 ..< zonePos]
    if marker in {'Z', 'z'}:
      if suffix.len != 1:
        failStream("invalid ISO date timezone: " & value)
    else:
      var digits = ""
      for c in suffix[1 .. ^1]:
        if c >= '0' and c <= '9':
          digits.add c
        elif c != ':':
          failStream("invalid ISO date timezone: " & value)
      if digits.len != 2 and digits.len != 4:
        failStream("invalid ISO date timezone: " & value)
      let hours = parseInt(digits[0 .. 1])
      let minutes = if digits.len == 4: parseInt(digits[2 .. 3]) else: 0
      if hours > 23 or minutes > 59:
        failStream("invalid ISO date timezone: " & value)
      zoneSeconds = hours * 3600 + minutes * 60
      if marker == '+':
        zoneSeconds = -zoneSeconds
  let dot = text.find('.')
  if dot > 10:
    text = text[0 ..< dot]
  try:
    if text.len == 10:
      result = parse(text, "yyyy-MM-dd", utc())
    else:
      result = parse(text, "yyyy-MM-dd'T'HH:mm:ss", utc())
  except CatchableError:
    failStream("invalid ISO date value: " & value)
  if zoneSeconds != 0:
    result = result + zoneSeconds.seconds

proc serialToDateTime(serial: float, date1904: bool): DateTime =
  let
    maxSerial = if date1904: 2957003.0 else: 2958465.0
    base =
      if date1904: dateTime(1904, mJan, 1, zone = utc())
      else: dateTime(1899, mDec, 31, zone = utc())
  if classify(serial) in {fcNan, fcInf, fcNegInf} or serial < 0.0 or
     serial > maxSerial:
    failStream("date serial outside Excel range: " & $serial)
  var adjusted = serial
  # Excel deliberately treats 1900 as a leap year; serial 60 is the fictitious
  # 1900-02-29, so later serials are shifted back by one day.
  if not date1904 and adjusted >= 60.0:
    adjusted -= 1.0
  let whole = floor(adjusted)
  let seconds = round((adjusted - whole) * 86400.0).int
  result = base + whole.int.days + seconds.seconds

proc dateTimeValue*(cell: XlsxStreamCell): DateTime =
  ## Convert a date cell to UTC. Serial numbers use the workbook's date system;
  ## ISO values from `t="d"` cells are parsed as UTC (timezone offsets, when
  ## present, are converted to UTC).
  if cell.kind != sctDate:
    failStream("cell " & cell.reference & " is not a date")
  if cell.value.len == 0:
    failStream("empty date in cell " & cell.reference)
  if cell.value.len >= 10 and cell.value[4] == '-' and cell.value[7] == '-':
    result = parseIsoDateTime(cell.value)
  else:
    let serial =
      try:
        parseFloatFast(cell.value)
      except ValueError:
        failStream("invalid date serial in cell " & cell.reference & ": " &
                   cell.value)
    result = serialToDateTime(serial, cell.date1904)

proc timeValue*(cell: XlsxStreamCell): Time =
  ## The same instant as `dateTimeValue`, as a `Time`.
  cell.dateTimeValue.toTime()

proc parseWorkbookSheets(xml: string, date1904: var bool,
                         definedNames: var seq[XlsxDefinedName],
                         workbookProtection: var XlsxStreamWorkbookProtection):
    seq[tuple[name, rid: string, visibility: XlsxSheetVisibility]] =
  var
    tokenizer = newXmlTokenizer()
    inSheets = false
    inDefinedNames = false
    inDefinedName = false
    definedText = ""
    current = XlsxDefinedName()
  tokenizer.addChunk(xml, final = true)
  while true:
    let token = tokenizer.next()
    case token.kind
    of xtEof: break
    of xtNeedMore: failStream("incomplete workbook.xml")
    of xtStart:
      if token.localIs("workbookPr"):
        let value = token.attrString("date1904").toLowerAscii
        date1904 = value == "1" or value == "true"
      elif token.localIs("workbookProtection"):
        workbookProtection.lockStructure = token.attrBool("lockStructure", false)
        workbookProtection.lockWindows = token.attrBool("lockWindows", false)
        workbookProtection.password = token.attrString("workbookPassword")
        workbookProtection.algorithmName = token.attrString("workbookAlgorithmName")
        workbookProtection.hashValue = token.attrString("workbookHashValue")
        workbookProtection.saltValue = token.attrString("workbookSaltValue")
        if token.hasAttr("workbookSpinCount"):
          workbookProtection.spinCount = token.attrInt("workbookSpinCount", 0)
      elif token.localIs("sheets"):
        inSheets = true
      elif inSheets and token.localIs("sheet"):
        let
          name = token.attrString("name")
          rid = token.attrString("id")
          state = token.attrString("state").toLowerAscii
        if name.len > 0 and rid.len > 0:
          let visibility =
            case state
            of "", "visible": svVisible
            of "hidden": svHidden
            of "veryhidden": svVeryHidden
            else: failStream("invalid sheet state " & state & " for " & name)
          result.add (name, rid, visibility)
      elif token.localIs("definedNames"):
        inDefinedNames = true
      elif inDefinedNames and token.localIs("definedName"):
        inDefinedName = true
        definedText = ""
        current = XlsxDefinedName(
          name: token.attrString("name"),
          sheetIndex: token.attrInt("localSheetId", -1),
          hidden: token.attrBool("hidden", false)
        )
        if current.name.len == 0:
          failStream("definedName without a name")
    of xtEnd:
      if token.localIs("sheets"):
        inSheets = false
      elif token.localIs("definedNames"):
        inDefinedNames = false
      elif inDefinedName and token.localIs("definedName"):
        inDefinedName = false
        current.value = definedText
        definedNames.add current
    of xtText, xtCData:
      if inDefinedName:
        definedText.add token.text.sliceString
    else:
      discard
  for item in definedNames:
    if item.sheetIndex >= result.len:
      failStream("defined name " & item.name & " has invalid localSheetId " &
                 $item.sheetIndex)

proc relationshipTarget(rels: seq[XlsxRelationship], rid, suffix: string): string =
  for rel in rels:
    if rel.id == rid and rel.mode == tmInternal and rel.kind.endsWith(suffix):
      return rel.target
  failStream("relationship " & rid & " of type " & suffix & " not found")

proc collectSpans(tokenizer: XlsxXmlTokenizer, state: var SpanIndexState,
                  spans: var seq[SharedStringSpan]) =
  while true:
    let token = tokenizer.next()
    case token.kind
    of xtEof, xtNeedMore:
      break
    of xtStart:
      if token.localIs("si"):
        state.start = tokenizer.tagStartOffset(token.name)
        state.hasRuns = false
        if token.selfClosing:
          spans.add (state.start, tokenizer.absolutePosition - state.start, false)
          state.start = -1
      elif state.start >= 0 and token.localIs("r"):
        state.hasRuns = true
    of xtEnd:
      if token.localIs("si") and state.start >= 0 and not token.syntheticEnd:
        spans.add (state.start, tokenizer.absolutePosition - state.start,
                   state.hasRuns)
        state.start = -1
    else:
      discard

proc indexSharedStringsFromString(xml: string, spans: var seq[SharedStringSpan]) =
  var
    tokenizer = newXmlTokenizer()
    state = SpanIndexState(start: -1)
    pos = 0
  while pos < xml.len:
    let count = min(ChunkSize, xml.len - pos)
    tokenizer.addChunk(xml.toOpenArrayByte(pos, pos + count - 1),
                       final = pos + count == xml.len)
    pos += count
    tokenizer.collectSpans(state, spans)

proc collectSharedStringsFromString(xml: string, values: var seq[string],
                                    riches: var seq[RichTexts]) =
  ## Single-pass decode for ssmMemory: avoids indexing then re-tokenizing spans.
  var
    tokenizer = newXmlTokenizer()
    state = newRichTextState()
    current = ""
    inSi = false
    pos = 0
  while pos < xml.len:
    let count = min(ChunkSize, xml.len - pos)
    tokenizer.addChunk(xml.toOpenArrayByte(pos, pos + count - 1),
                       final = pos + count == xml.len)
    pos += count
    while true:
      let token = tokenizer.next()
      case token.kind
      of xtEof, xtNeedMore:
        break
      of xtStart:
        if token.localIs("si"):
          inSi = true
          current.setLen(0)
          state = newRichTextState()
          if token.selfClosing:
            values.add ""
            riches.add @[]
            inSi = false
        elif inSi:
          token.observeRichToken(state, current)
      of xtEnd:
        if inSi:
          token.observeRichToken(state, current)
          if token.localIs("si") and not token.syntheticEnd:
            values.add current
            riches.add state.runs
            inSi = false
      of xtText, xtCData:
        if inSi:
          token.observeRichToken(state, current)
      else:
        discard

proc indexSharedStringsFromMemory(data: ptr UncheckedArray[byte], length: int,
                                  spans: var seq[SharedStringSpan]) =
  var
    tokenizer = newXmlTokenizer()
    state = SpanIndexState(start: -1)
    pos = 0
  while pos < length:
    let count = min(ChunkSize, length - pos)
    var buffer: array[ChunkSize, byte]
    copyMem(buffer[0].addr, addr(data[pos]), count)
    tokenizer.addChunk(buffer.toOpenArray(0, count - 1),
                       final = pos + count == length)
    pos += count
    tokenizer.collectSpans(state, spans)

proc decodeSharedString(xml: string, span: SharedStringSpan,
                        riches: var RichTexts): string =
  riches = @[]
  if span.length <= 0:
    return ""
  var
    tokenizer = newXmlTokenizer()
    state = newRichTextState()
  tokenizer.addChunk(xml.toOpenArrayByte(span.start, span.start + span.length - 1),
                      final = true)
  tokenizer.collectRichText(state, result)
  riches = state.runs

proc decodeSharedString(xml: string, span: SharedStringSpan): string =
  var ignored: RichTexts
  decodeSharedString(xml, span, ignored)

proc decodeSharedString(data: ptr UncheckedArray[byte],
                         span: SharedStringSpan, riches: var RichTexts): string =
  riches = @[]
  if span.length <= 0:
    return ""
  var
    tokenizer = newXmlTokenizer()
    state = newRichTextState()
    pos = 0
  while pos < span.length:
    let count = min(ChunkSize, span.length - pos)
    var buffer: array[ChunkSize, byte]
    copyMem(buffer[0].addr, addr(data[span.start + pos]), count)
    tokenizer.addChunk(buffer.toOpenArray(0, count - 1),
                       final = pos + count == span.length)
    pos += count
    tokenizer.collectRichText(state, result)
  riches = state.runs

proc decodeSharedString(data: ptr UncheckedArray[byte],
                         span: SharedStringSpan): string =
  var ignored: RichTexts
  decodeSharedString(data, span, ignored)

proc cleanupSharedStrings(reader: XlsxReader) =
  if reader.hasSharedMemFile:
    reader.sharedMemFile.close()
    reader.hasSharedMemFile = false
  if reader.sharedTempPath.len > 0:
    try:
      removeFile(reader.sharedTempPath)
    except OSError:
      discard
    reader.sharedTempPath = ""

proc writeSharedStringsTemp(reader: XlsxReader, part: string) =
  let (cfile, path) = createTempFile("xl-sharedstrings-", ".xml",
                                     reader.options.tempDir)
  reader.sharedTempPath = path
  var
    stream = reader.pkg.openPartStream(part)
    buffer: array[ChunkSize, byte]
  try:
    while true:
      let got = stream.read(buffer)
      if got == 0:
        break
      if cfile.writeBuffer(buffer[0].addr, got) != got:
        raise newException(IOError, "cannot write sharedStrings temp file: " & path)
    close cfile
  except CatchableError:
    close cfile
    removeFile(path)
    reader.sharedTempPath = ""
    raise

proc loadStyles(reader: XlsxReader, workbookPart: string) =
  let rels = reader.pkg.relationships(workbookPart)
  var part = ""
  for rel in rels:
    if rel.mode == tmInternal and rel.kind.endsWith("/styles"):
      part = rel.target
      break
  if part.len == 0 and reader.pkg.hasPart("xl/styles.xml"):
    part = "xl/styles.xml"
  if part.len == 0 or not reader.pkg.hasPart(part):
    return

  var
    tokenizer = newXmlTokenizer()
    inNumFmts = false
    inCellXfs = false
    fmtId = 0
    formatCode = ""
    ids: seq[int] = @[]
    custom = initTable[int, string]()
  tokenizer.addChunk(reader.pkg.readPart(part), final = true)
  while true:
    let token = tokenizer.next()
    case token.kind
    of xtEof: break
    of xtNeedMore: failStream("incomplete styles.xml")
    of xtStart:
      if token.localIs("numFmts"):
        inNumFmts = true
      elif inNumFmts and token.localIs("numFmt"):
        fmtId = token.attrInt("numFmtId", -1)
        formatCode = token.attrString("formatCode")
      elif token.localIs("cellXfs"):
        inCellXfs = true
      elif inCellXfs and token.localIs("xf"):
        ids.add token.attrInt("numFmtId", 0)
    of xtEnd:
      if token.localIs("numFmt") and inNumFmts:
        if fmtId >= 0 and formatCode.len > 0:
          custom[fmtId] = formatCode
        formatCode = ""
      elif token.localIs("numFmts"):
        inNumFmts = false
      elif token.localIs("cellXfs"):
        inCellXfs = false
    else:
      discard

  reader.styleIsDate.setLen(ids.len)
  for i, id in ids:
    reader.styleIsDate[i] =
      (id >= 14 and id <= 22) or (id >= 45 and id <= 47) or
      (custom.hasKey(id) and isDateFormatCode(custom[id]))

proc loadSharedStrings(reader: XlsxReader, workbookPart: string) =
  let rels = reader.pkg.relationships(workbookPart)
  var part = ""
  for rel in rels:
    if rel.mode == tmInternal and rel.kind.endsWith("/sharedStrings"):
      part = rel.target
      break
  if part.len == 0 and reader.pkg.hasPart("xl/sharedStrings.xml"):
    part = "xl/sharedStrings.xml"
  if part.len == 0 or not reader.pkg.hasPart(part):
    return

  case reader.options.sharedStrings
  of ssmMemory:
    let xml = reader.pkg.readPart(part)
    collectSharedStringsFromString(xml, reader.sharedValues, reader.sharedRiches)
  of ssmLazy:
    reader.sharedData = reader.pkg.readPart(part)
    indexSharedStringsFromString(reader.sharedData, reader.sharedSpans)
  of ssmMmap:
    try:
      reader.writeSharedStringsTemp(part)
      reader.sharedMemFile = memfiles.open(reader.sharedTempPath)
      reader.hasSharedMemFile = true
      let data = cast[ptr UncheckedArray[byte]](reader.sharedMemFile.mem)
      indexSharedStringsFromMemory(data, reader.sharedMemFile.size,
                                   reader.sharedSpans)
    except CatchableError:
      reader.cleanupSharedStrings()
      raise

proc sharedStringCount(reader: XlsxReader): int =
  case reader.options.sharedStrings
  of ssmMemory: reader.sharedValues.len
  of ssmLazy, ssmMmap: reader.sharedSpans.len

proc sharedStringAt(reader: XlsxReader, index: int): string =
  case reader.options.sharedStrings
  of ssmMemory:
    reader.sharedValues[index]
  of ssmLazy:
    decodeSharedString(reader.sharedData, reader.sharedSpans[index])
  of ssmMmap:
    let data = cast[ptr UncheckedArray[byte]](reader.sharedMemFile.mem)
    decodeSharedString(data, reader.sharedSpans[index])

proc hasSharedStringRuns*(reader: XlsxReader, index: int): bool =
  ## Whether shared string `index` contains formatted runs.
  if index < 0 or index >= reader.sharedStringCount:
    failStream("shared string index out of range: " & $index)
  case reader.options.sharedStrings
  of ssmMemory: reader.sharedRiches[index].len > 0
  of ssmLazy, ssmMmap: reader.sharedSpans[index].hasRuns

proc sharedStringRiches*(reader: XlsxReader, index: int): RichTexts =
  ## Run-level text and fonts of shared string `index`.
  ##
  ## Plain strings return an empty sequence. In memory mode the runs are
  ## decoded once at open time; in lazy and mmap modes they are decoded on
  ## demand only when the span actually contains runs.
  if index < 0 or index >= reader.sharedStringCount:
    failStream("shared string index out of range: " & $index)
  case reader.options.sharedStrings
  of ssmMemory:
    return reader.sharedRiches[index]
  of ssmLazy:
    if not reader.sharedSpans[index].hasRuns: return @[]
    # `decodeSharedString` writes the runs into `result` and returns the text.
    discard decodeSharedString(reader.sharedData, reader.sharedSpans[index],
                               result)
  of ssmMmap:
    if not reader.sharedSpans[index].hasRuns: return @[]
    let data = cast[ptr UncheckedArray[byte]](reader.sharedMemFile.mem)
    discard decodeSharedString(data, reader.sharedSpans[index], result)

proc tableAttrInt(node: XlsxSpandomNode, name, part: string): int =
  let value = node.attrValue(name)
  if value.len == 0: return -1
  try:
    result = parseInt(value)
  except ValueError:
    failStream("invalid table attribute " & name & " in " & part)

proc tableAttrBool(node: XlsxSpandomNode, name: string): bool =
  let value = node.attrValue(name)
  result = value == "1" or value == "true"

proc parseTablePart(partName, xml: string): XlsxTable =
  ## Parse one small `tableN.xml` part into typed table metadata.
  var doc: XlsxXmlSpanDom
  try:
    doc = parseSpandom(xml)
  except CatchableError:
    failStream("invalid table XML in " & partName)
  let root = doc.root
  if root.localName != "table":
    failStream("table part root is not <table> in " & partName)
  result.partName = partName
  result.id = root.tableAttrInt("id", partName)
  result.name = root.attrValue("name")
  result.displayName = root.attrValue("displayName")
  result.reference = root.attrValue("ref")
  result.totalsRowShown = root.tableAttrBool("totalsRowShown")
  result.hasExtensions = root.findChild("extLst") != nil
  if result.id < 1 or result.name.len == 0 or result.displayName.len == 0 or
     result.reference.len == 0:
    failStream("table part is missing required attributes in " & partName)
  discard parseCellRange(result.reference)
  for child in root.children:
    if child.name.len == 0:
      continue
    case child.localName
    of "autoFilter":
      result.autoFilterRef = child.attrValue("ref")
      if result.autoFilterRef.len > 0:
        discard parseCellRange(result.autoFilterRef)
    of "tableColumns":
      for columnNode in child.children:
        if columnNode.name.len == 0 or columnNode.localName != "tableColumn":
          continue
        result.columns.add XlsxTableColumn(
          id: columnNode.tableAttrInt("id", partName),
          name: columnNode.attrValue("name"),
          totalsRowFunction: columnNode.attrValue("totalsRowFunction"),
          totalsRowLabel: columnNode.attrValue("totalsRowLabel"))
    of "tableStyleInfo":
      result.styleInfo = XlsxTableStyleInfo(
        name: child.attrValue("name"),
        showFirstColumn: child.tableAttrBool("showFirstColumn"),
        showLastColumn: child.tableAttrBool("showLastColumn"),
        showRowStripes: child.tableAttrBool("showRowStripes"),
        showColumnStripes: child.tableAttrBool("showColumnStripes"))
    else: discard

proc loadTables(reader: XlsxReader, sheet: XlsxStreamSheet) =
  ## Read small table parts related to `sheet` without touching `sheetData`.
  for rel in reader.pkg.relationships(sheet.part):
    if rel.mode != tmInternal or not rel.kind.endsWith("/table"):
      continue
    if not reader.pkg.hasPart(rel.target):
      failStream("table relationship target not found: " & rel.target)
    sheet.tables.add parseTablePart(rel.target, reader.pkg.readPart(rel.target))

proc commentTextOf(node: XlsxSpandomNode): string =
  ## Concatenate decoded text from a node and all of its descendants.
  if node == nil: return ""
  for child in node.children:
    if child.name.len == 0:
      result.add child.text
    else:
      result.add commentTextOf(child)

proc parseCommentsPart(partName, xml: string): seq[XlsxComment] =
  ## Parse one small `commentsN.xml` part into typed legacy notes.
  var doc: XlsxXmlSpanDom
  try:
    doc = parseSpandom(xml)
  except CatchableError:
    failStream("invalid comments XML in " & partName)
  let root = doc.root
  if root.localName != "comments":
    failStream("comments part root is not <comments> in " & partName)

  var authors: seq[string] = @[]
  let authorsNode = root.findChild("authors")
  if authorsNode != nil:
    for author in authorsNode.children:
      if author.name.len > 0 and author.localName == "author":
        authors.add commentTextOf(author)

  let list = root.findChild("commentList")
  if list == nil: return
  for node in list.children:
    if node.name.len == 0 or node.localName != "comment":
      continue
    let reference = node.attrValue("ref")
    if reference.len == 0:
      failStream("comment without ref in " & partName)
    discard parseCellRef(reference)
    let authorValue = node.attrValue("authorId")
    var authorId = -1
    if authorValue.len > 0:
      try:
        authorId = parseInt(authorValue)
      except ValueError:
        failStream("invalid comment authorId in " & partName)
    if authorId < 0 or authorId >= authors.len:
      failStream("comment authorId out of range in " & partName)
    let textNode = node.findChild("text")
    result.add XlsxComment(
      reference: reference,
      author: authors[authorId],
      authorId: authorId,
      shapeId: node.attrValue("shapeId"),
      text: commentTextOf(textNode),
      textXml: (if textNode == nil: "" else: doc.serializeNode(textNode)),
      partName: partName)

proc findDescendant(node: XlsxSpandomNode, localName: string): XlsxSpandomNode =
  ## First descendant element with `localName`, or nil.
  if node == nil: return nil
  for child in node.children:
    if child.name.len == 0: continue
    if child.localName == localName: return child
    let found = findDescendant(child, localName)
    if found != nil: return found
  nil

proc parseVmlInt(node: XlsxSpandomNode, part: string): int =
  ## Parse an integer from a decoded VML `<x:Row>` or `<x:Column>` node.
  if node == nil: return -1
  try:
    result = parseInt(commentTextOf(node).strip())
  except ValueError:
    failStream("invalid VML anchor in " & part)

proc parseVmlDrawing(partName, xml: string, comments: var seq[XlsxComment]) =
  ## Attach raw note shapes to comments by their zero-based row and column.
  var doc: XlsxXmlSpanDom
  try:
    doc = parseSpandom(xml)
  except CatchableError:
    failStream("invalid VML XML in " & partName)
  if doc.root.localName != "xml":
    failStream("VML part root is not <xml> in " & partName)
  for shape in doc.root.children:
    if shape.name.len == 0 or shape.localName != "shape":
      continue
    let client = findDescendant(shape, "ClientData")
    if client == nil or client.attrValue("ObjectType") != "Note":
      continue
    let row = parseVmlInt(findDescendant(client, "Row"), partName)
    let col = parseVmlInt(findDescendant(client, "Column"), partName)
    if row < 0 or col < 0:
      continue
    for comment in comments.mitems:
      let position = parseCellRef(comment.reference)
      if position.row == row and position.col == col:
        comment.shapeXml = doc.serializeNode(shape)
        break

proc loadComments(reader: XlsxReader, sheet: XlsxStreamSheet) =
  ## Read small comments parts related to `sheet` without touching `sheetData`.
  let rels = reader.pkg.relationships(sheet.part)
  for rel in rels:
    if rel.mode != tmInternal or not rel.kind.endsWith("/comments"):
      continue
    if not reader.pkg.hasPart(rel.target):
      failStream("comments relationship target not found: " & rel.target)
    var partComments = parseCommentsPart(rel.target,
                                         reader.pkg.readPart(rel.target))
    for vmlRel in rels:
      if vmlRel.mode != tmInternal or not vmlRel.kind.endsWith("/vmlDrawing"):
        continue
      if not reader.pkg.hasPart(vmlRel.target):
        failStream("VML relationship target not found: " & vmlRel.target)
      parseVmlDrawing(vmlRel.target, reader.pkg.readPart(vmlRel.target),
                      partComments)
    for comment in partComments:
      sheet.comments.add comment

proc imageChildInt64(node: XlsxSpandomNode, name, part: string): int64 =
  ## Parse an integer child such as `<xdr:colOff>` into EMU units.
  let child = node.findChild(name)
  if child == nil: return -1
  let value = commentTextOf(child).strip()
  if value.len == 0: return -1
  try:
    result = int64(parseInt(value))
  except ValueError:
    failStream("invalid image child " & name & " in " & part)

proc imagePoint(node: XlsxSpandomNode, part: string): tuple[col, row: int,
                                                          colOff, rowOff: int64] =
  ## Parse a direct `<xdr:from>` or `<xdr:to>` child of an anchor.
  if node == nil:
    failStream("image anchor is missing a cell position in " & part)
  result.col = int(imageChildInt64(node, "col", part))
  result.row = int(imageChildInt64(node, "row", part))
  result.colOff = imageChildInt64(node, "colOff", part)
  result.rowOff = imageChildInt64(node, "rowOff", part)
  if result.col < 0 or result.row < 0:
    failStream("image anchor has an invalid cell position in " & part)

proc imageAttrInt64(node: XlsxSpandomNode, name, part: string): int64 =
  let value = node.attrValue(name)
  if value.len == 0: return -1
  try:
    result = int64(parseInt(value))
  except ValueError:
    failStream("invalid image attribute " & name & " in " & part)

proc imageExtent(node: XlsxSpandomNode, part: string): tuple[width, height: int64] =
  if node == nil:
    failStream("image anchor is missing an extent in " & part)
  result.width = imageAttrInt64(node, "cx", part)
  result.height = imageAttrInt64(node, "cy", part)
  if result.width < 0 or result.height < 0:
    failStream("image anchor has an invalid extent in " & part)

proc parseImageAnchor(node: XlsxSpandomNode, part: string): XlsxImageAnchor =
  ## Convert one `xdr:*Anchor` element into typed geometry.
  ##
  ## Unspecified fields stay at -1 so callers can distinguish them from zero.
  result.kind = xiakUnknown
  result.fromCol = -1
  result.fromRow = -1
  result.fromColOffset = -1
  result.fromRowOffset = -1
  result.toCol = -1
  result.toRow = -1
  result.toColOffset = -1
  result.toRowOffset = -1
  result.posX = -1
  result.posY = -1
  result.width = -1
  result.height = -1
  case node.localName
  of "twoCellAnchor":
    result.kind = xiakTwoCell
    result.editAs = node.attrValue("editAs")
    let fromPoint = imagePoint(node.findChild("from"), part)
    let toPoint = imagePoint(node.findChild("to"), part)
    result.fromCol = fromPoint.col
    result.fromRow = fromPoint.row
    result.fromColOffset = fromPoint.colOff
    result.fromRowOffset = fromPoint.rowOff
    result.toCol = toPoint.col
    result.toRow = toPoint.row
    result.toColOffset = toPoint.colOff
    result.toRowOffset = toPoint.rowOff
    var extentNode: XlsxSpandomNode = nil
    let picNode = node.findChild("pic")
    if picNode != nil:
      let shape = findDescendant(picNode, "spPr")
      let xfrmNode = (if shape == nil: nil else: shape.findChild("xfrm"))
      extentNode = (if xfrmNode == nil: nil else: xfrmNode.findChild("ext"))
    if extentNode == nil:
      let frameNode = findDescendant(node, "graphicFrame")
      let xfrmNode = (if frameNode == nil: nil else: frameNode.findChild("xfrm"))
      extentNode = (if xfrmNode == nil: nil else: xfrmNode.findChild("ext"))
    if extentNode == nil:
      extentNode = node.findChild("ext")
    if extentNode != nil:
      let extent = imageExtent(extentNode, part)
      result.width = extent.width
      result.height = extent.height
  of "oneCellAnchor":
    result.kind = xiakOneCell
    let fromPoint = imagePoint(node.findChild("from"), part)
    let extent = imageExtent(node.findChild("ext"), part)
    result.fromCol = fromPoint.col
    result.fromRow = fromPoint.row
    result.fromColOffset = fromPoint.colOff
    result.fromRowOffset = fromPoint.rowOff
    result.width = extent.width
    result.height = extent.height
  of "absoluteAnchor":
    result.kind = xiakAbsolute
    let position = node.findChild("pos")
    result.posX = imageAttrInt64(position, "x", part)
    result.posY = imageAttrInt64(position, "y", part)
    if position == nil or result.posX < 0 or result.posY < 0:
      failStream("image anchor has an invalid position in " & part)
    let extent = imageExtent(node.findChild("ext"), part)
    result.width = extent.width
    result.height = extent.height
  else: discard

proc drawingInt(node: XlsxSpandomNode, part: string): int =
  let value = node.attrValue("val")
  if value.len == 0: return -1
  try:
    result = parseInt(value)
  except ValueError:
    failStream("invalid integer attribute in " & part)

proc chartText(node: XlsxSpandomNode): string =
  ## Concatenate every cached text run below `node`.
  if node == nil: return ""
  for child in node.children:
    if child.name.len == 0:
      result.add child.text
    else:
      result.add chartText(child)

proc chartReference(parent: XlsxSpandomNode, name: string): string =
  let node = parent.findChild(name)
  if node == nil: return ""
  let formula = findDescendant(node, "f")
  if formula == nil: return ""
  chartText(formula)

proc chartSeriesOf(node: XlsxSpandomNode, part: string): XlsxChartSeries =
  result.index = drawingInt(node.findChild("idx"), part)
  result.order = drawingInt(node.findChild("order"), part)
  let title = node.findChild("tx")
  if title != nil:
    let formula = findDescendant(title, "f")
    if formula != nil:
      result.nameRef = chartText(formula)
    result.name = chartText(findDescendant(title, "strCache"))
  result.categoryRef = chartReference(node, "cat")
  result.valueRef = chartReference(node, "val")

proc parseChartPart(partName, xml: string): (XlsxChartType, string,
                                            seq[XlsxChartSeries]) =
  ## Parse chart kind, cached title and series from one small chart part.
  var doc: XlsxXmlSpanDom
  try:
    doc = parseSpandom(xml)
  except CatchableError:
    failStream("invalid chart XML in " & partName)
  if doc.root.localName != "chartSpace":
    failStream("chart part root is not <chartSpace> in " & partName)
  let plot = findDescendant(doc.root, "plotArea")
  if plot != nil:
    for child in plot.children:
      if child.name.len == 0: continue
      case child.localName
      of "barChart":
        if result[0] == xctUnknown: result[0] = xctBar
      of "lineChart":
        if result[0] == xctUnknown: result[0] = xctLine
      of "pieChart":
        if result[0] == xctUnknown: result[0] = xctPie
      of "scatterChart":
        if result[0] == xctUnknown: result[0] = xctScatter
      else: discard
      if child.localName.endsWith("Chart"):
        for series in child.children:
          if series.localName == "ser":
            result[2].add chartSeriesOf(series, partName)
  let title = findDescendant(doc.root, "title")
  if title != nil:
    result[1] = chartText(findDescendant(title, "tx"))

proc findDrawingRel(reader: XlsxReader, rels: seq[XlsxRelationship],
                    rid, kind, partName: string): XlsxRelationship =
  for rel in rels:
    if rel.id == rid:
      if rel.mode != tmInternal or not rel.kind.endsWith(kind):
        failStream("drawing relationship target is not internal in " & partName)
      if not reader.pkg.hasPart(rel.target):
        failStream("drawing relationship target not found: " & rel.target)
      return rel
  failStream("drawing relationship not found in " & partName & ": " & rid)

proc parseDrawingPart(reader: XlsxReader, partName,
                      xml: string): (seq[XlsxImage], seq[XlsxChart]) =
  ## Parse one small `drawingN.xml` part and resolve its image/chart relations.
  var doc: XlsxXmlSpanDom
  try:
    doc = parseSpandom(xml)
  except CatchableError:
    failStream("invalid drawing XML in " & partName)
  if doc.root.localName != "wsDr":
    failStream("drawing part root is not <wsDr> in " & partName)
  let rels = reader.pkg.relationships(partName)
  for node in doc.root.children:
    if node.name.len == 0:
      continue
    if node.localName != "twoCellAnchor" and
       node.localName != "oneCellAnchor" and
       node.localName != "absoluteAnchor":
      continue
    let pic = findDescendant(node, "pic")
    if pic != nil:
      let blip = findDescendant(pic, "blip")
      if blip == nil:
        failStream("image anchor has no <a:blip> in " & partName)
      let embed = blip.attrValue("embed")
      if embed.len == 0:
        failStream("image blip has no r:embed in " & partName)
      let mediaRel = reader.findDrawingRel(rels, embed, "/image", partName)
      let properties = findDescendant(pic, "cNvPr")
      var id = -1
      if properties != nil:
        let idValue = properties.attrValue("id")
        if idValue.len > 0:
          try:
            id = parseInt(idValue)
          except ValueError:
            failStream("invalid image id in " & partName)
      result[0].add XlsxImage(
        id: id,
        name: (if properties == nil: "" else: properties.attrValue("name")),
        description: (if properties == nil: "" else: properties.attrValue("descr")),
        anchor: parseImageAnchor(node, partName),
        drawingPart: partName,
        mediaPart: mediaRel.target,
        mediaType: reader.pkg.part(mediaRel.target).contentType,
        data: (if reader.options.readImageData:
                 reader.pkg.readPart(mediaRel.target) else: ""),
        rawXml: doc.serializeNode(node))
      continue
    let frame = findDescendant(node, "graphicFrame")
    if frame == nil: continue
    let chartNode = findDescendant(frame, "chart")
    if chartNode == nil: continue
    let rid = chartNode.attrValue("id")
    if rid.len == 0:
      failStream("chart frame has no r:id in " & partName)
    let chartRel = reader.findDrawingRel(rels, rid, "/chart", partName)
    let chartXml = reader.pkg.readPart(chartRel.target)
    let parsed = parseChartPart(chartRel.target, chartXml)
    let properties = findDescendant(frame, "cNvPr")
    var id = -1
    if properties != nil:
      let idValue = properties.attrValue("id")
      if idValue.len > 0:
        try:
          id = parseInt(idValue)
        except ValueError:
          failStream("invalid chart id in " & partName)
    result[1].add XlsxChart(
      chartType: parsed[0],
      title: parsed[1],
      series: parsed[2],
      anchor: parseImageAnchor(node, partName),
      id: id,
      name: (if properties == nil: "" else: properties.attrValue("name")),
      description: (if properties == nil: "" else: properties.attrValue("descr")),
      drawingPart: partName,
      chartPart: chartRel.target,
      data: (if reader.options.readChartData: chartXml else: ""),
      rawXml: doc.serializeNode(node))

proc loadDrawings(reader: XlsxReader, sheet: XlsxStreamSheet) =
  ## Read picture and chart metadata from small drawing parts related to `sheet`.
  for rel in reader.pkg.relationships(sheet.part):
    if rel.mode != tmInternal or not rel.kind.endsWith("/drawing"):
      continue
    if not reader.pkg.hasPart(rel.target):
      failStream("drawing relationship target not found: " & rel.target)
    let parsed = reader.parseDrawingPart(rel.target,
                                         reader.pkg.readPart(rel.target))
    for image in parsed[0]:
      sheet.images.add image
    for chart in parsed[1]:
      sheet.charts.add chart

proc resetSheetMetadata(sheet: XlsxStreamSheet) =
  sheet.dimension = XlsxCellRange()
  sheet.mergedCells.setLen(0)
  sheet.columns.setLen(0)
  sheet.outlinePr = XlsxOutlinePr()
  sheet.sheetFormatPr = XlsxSheetFormatPr()
  sheet.views.setLen(0)
  sheet.autoFilter = none(XlsxAutoFilter)
  sheet.dataValidations.setLen(0)
  sheet.conditionalFormatting.setLen(0)
  sheet.tables.setLen(0)
  sheet.comments.setLen(0)
  sheet.images.setLen(0)
  sheet.charts.setLen(0)
  sheet.sparklines.setLen(0)
  sheet.hasExtensions = false
  sheet.extensionXml = ""
  sheet.printOptions = none(XlsxPrintOptions)
  sheet.pageMargins = none(XlsxPageMargins)
  sheet.pageSetup = none(XlsxPageSetup)
  sheet.headerFooter = none(XlsxHeaderFooter)
  # printArea/printTitles come from workbook defined names, attached at open.
  sheet.protection = none(XlsxStreamSheetProtection)

proc loadSheetMetadataInternal(reader: XlsxReader, sheet: XlsxStreamSheet) =
  ## Read `<dimension>`, `<sheetPr>`, `<sheetFormatPr>`, `<cols>`,
  ## `<sheetViews>`, `<autoFilter>`, `<mergeCells>`, `<dataValidations>`,
  ## `<conditionalFormatting>` and page settings in one bounded pass. The
  ## `sheetData` elements are ignored here, so memory use does not depend on the
  ## number of cells. Table parts are read through worksheet relationships in
  ## a separate bounded pass. The package is reopened as a fresh ZIP entry
  ## stream, so this can run before, after or independently of row iteration.
  if reader.closed:
    failStream("cannot load sheet metadata from a closed reader")
  var
    stream = reader.pkg.openPartStream(sheet.part)
    tokenizer = newXmlTokenizer()
    buffer: array[ChunkSize, byte]
    inSheetPr = false
    inSheetProtection = false
    inCols = false
    inMerges = false
    inViews = false
    inView = false
    view: XlsxSheetView
    inAutoFilter = false
    inFilterColumn = false
    inFilters = false
    inCustomFilters = false
    filter: XlsxAutoFilter
    filterColumnIndex = -1
    inDataValidations = false
    validationIndex = -1
    formulaField = ""
    inConditionalFormatting = false
    formatIndex = -1
    ruleIndex = -1
    ruleElement = ""
    formulaIndex = -1
    extensionDepth = 0
    sparkGroupIndex = -1
    sparklineIndex = -1
    sparkField = ""
    inHeaderFooter = false
    headerFooter: XlsxHeaderFooter
    headerField = ""
    running = true

  while running:
    let got = stream.read(buffer)
    if got > 0:
      tokenizer.addChunk(buffer.toOpenArray(0, got - 1))
    else:
      tokenizer.addChunk([], final = true)

    while running:
      let token = tokenizer.next()
      case token.kind
      of xtNeedMore: break
      of xtEof: running = false
      else: discard
      if not running:
        break

      case token.kind
      of xtStart:
        if token.localIs("sheetData"):
          # Skip sheetData body: metadata lives outside it. Use a tokenizer-level
          # byte scan (no token/text/attr decoding) that respects nesting,
          # comments, CDATA, PIs, quoted attrs and chunk boundaries.
          if token.selfClosing:
            continue
          var skipDepth = 1
          while not tokenizer.skipElementBody("sheetData", skipDepth):
            let got2 = stream.read(buffer)
            if got2 > 0:
              tokenizer.addChunk(buffer.toOpenArray(0, got2 - 1))
            else:
              tokenizer.addChunk([], final = true)
          continue
        if extensionDepth > 0:
          if token.localIs("extLst"):
            inc extensionDepth
          elif token.localIs("sparklineGroup"):
            sheet.sparklines.add parseSparklineGroup(token)
            sparkGroupIndex = sheet.sparklines.high
            sparklineIndex = -1
            sparkField = ""
          elif sparkGroupIndex >= 0 and token.localIs("colorSeries"):
            sheet.sparklines[sparkGroupIndex].colors.add parseSparklineColor(
              token, xsckSeries)
          elif sparkGroupIndex >= 0 and token.localIs("colorNegative"):
            sheet.sparklines[sparkGroupIndex].colors.add parseSparklineColor(
              token, xsckNegative)
          elif sparkGroupIndex >= 0 and token.localIs("colorAxis"):
            sheet.sparklines[sparkGroupIndex].colors.add parseSparklineColor(
              token, xsckAxis)
          elif sparkGroupIndex >= 0 and token.localIs("colorMarkers"):
            sheet.sparklines[sparkGroupIndex].colors.add parseSparklineColor(
              token, xsckMarkers)
          elif sparkGroupIndex >= 0 and token.localIs("colorFirst"):
            sheet.sparklines[sparkGroupIndex].colors.add parseSparklineColor(
              token, xsckFirst)
          elif sparkGroupIndex >= 0 and token.localIs("colorLast"):
            sheet.sparklines[sparkGroupIndex].colors.add parseSparklineColor(
              token, xsckLast)
          elif sparkGroupIndex >= 0 and token.localIs("colorHigh"):
            sheet.sparklines[sparkGroupIndex].colors.add parseSparklineColor(
              token, xsckHigh)
          elif sparkGroupIndex >= 0 and token.localIs("colorLow"):
            sheet.sparklines[sparkGroupIndex].colors.add parseSparklineColor(
              token, xsckLow)
          elif sparkGroupIndex >= 0 and token.localIs("sparkline"):
            sheet.sparklines[sparkGroupIndex].sparklines.add XlsxSparkline()
            sparklineIndex = sheet.sparklines[sparkGroupIndex].sparklines.high
            sparkField = ""
          elif sparklineIndex >= 0 and token.localIs("f"):
            sparkField = "formula"
          elif sparklineIndex >= 0 and token.localIs("sqref"):
            sparkField = "location"
        elif token.localIs("dimension"):
          let reference = token.attrString("ref")
          if reference.len > 0:
            sheet.dimension = parseCellRange(reference)
        elif token.localIs("sheetPr"):
          inSheetPr = true
        elif token.localIs("sheetProtection"):
          inSheetProtection = true
          var p: XlsxStreamSheetProtection
          p.enabled = token.attrBool("sheet", false)
          p.objects = token.attrBool("objects", false)
          p.scenarios = token.attrBool("scenarios", false)
          p.allowed = defaultAllowed()
          for action in ProtectedAction:
            let name = ooxmlAttribute(action)
            if token.hasAttr(name):
              applyAttribute(p.allowed, action, token.attrBool(name, false))
          p.password = token.attrString("password")
          p.algorithmName = token.attrString("algorithmName")
          p.hashValue = token.attrString("hashValue")
          p.saltValue = token.attrString("saltValue")
          if token.hasAttr("spinCount"):
            p.spinCount = token.attrInt("spinCount", 0)
          sheet.protection = some(p)
        elif inSheetPr and token.localIs("outlinePr"):
          sheet.outlinePr = parseOutlinePr(token)
        elif token.localIs("sheetFormatPr"):
          sheet.sheetFormatPr = parseSheetFormatPr(token, sheet.part)
        elif token.localIs("sheetViews"):
          inViews = true
        elif inViews and token.localIs("sheetView"):
          view = parseSheetView(token)
          inView = true
        elif inView and token.localIs("pane"):
          view.pane = parsePane(token, sheet.part)
        elif inView and token.localIs("selection"):
          view.selections.add parseSelection(token, sheet.part)
        elif token.localIs("autoFilter"):
          filter = parseAutoFilter(token, sheet.part)
          inAutoFilter = true
        elif inAutoFilter and token.localIs("filterColumn"):
          filter.columns.add parseFilterColumn(token, sheet.part)
          filterColumnIndex = filter.columns.high
          inFilterColumn = true
        elif inFilterColumn and token.localIs("filters"):
          filter.columns[filterColumnIndex].hasFilters = true
          filter.columns[filterColumnIndex].filters.blank =
            token.attrBool("blank", false)
          inFilters = true
        elif inFilters and token.localIs("filter"):
          filter.columns[filterColumnIndex].filters.values.add(
            token.attrString("val"))
        elif inFilterColumn and token.localIs("customFilters"):
          filter.columns[filterColumnIndex].hasCustomFilters = true
          filter.columns[filterColumnIndex].customFilters.useAnd =
            token.attrBool("and", false)
          inCustomFilters = true
        elif inCustomFilters and token.localIs("customFilter"):
          filter.columns[filterColumnIndex].customFilters.filters.add(
            XlsxCustomFilter(
              operator: parseFilterOperator(
                token.attrString("operator"), sheet.part),
              value: token.attrString("val")))
        elif inFilterColumn and token.localIs("top10"):
          filter.columns[filterColumnIndex].hasTop10 = true
        elif inFilterColumn and token.localIs("dynamicFilter"):
          filter.columns[filterColumnIndex].hasDynamicFilter = true
        elif inFilterColumn and token.localIs("colorFilter"):
          filter.columns[filterColumnIndex].hasColorFilter = true
        elif inFilterColumn and token.localIs("iconFilter"):
          filter.columns[filterColumnIndex].hasIconFilter = true
        elif inAutoFilter and token.localIs("extLst"):
          if inFilterColumn and filterColumnIndex >= 0:
            filter.columns[filterColumnIndex].hasExtensions = true
          else:
            filter.hasExtensions = true
        elif token.localIs("cols"):
          inCols = true
        elif inCols and token.localIs("col"):
          let
            first = token.attrInt("min", -1)
            last = token.attrInt("max", first)
          if first < 1 or last > MaxCols or first > last:
            failStream("invalid column range in " & sheet.part & ": " &
                       $first & ":" & $last)
          let widthText = token.attrString("width")
          var width = -1.0
          if widthText.len > 0:
            try:
              width = parseFloatFast(widthText)
            except ValueError:
              failStream("invalid column width in " & sheet.part & ": " &
                         widthText)
          sheet.columns.add XlsxColumnRange(
            first: first - 1,
            last: last - 1,
            hidden: token.attrBool("hidden", false),
            width: width,
            outlineLevel: token.attrInt("outlineLevel", -1),
            collapsed: token.attrBool("collapsed", false)
          )
        elif token.localIs("mergeCells"):
          inMerges = true
        elif inMerges and token.localIs("mergeCell"):
          let reference = token.attrString("ref")
          if reference.len == 0:
            failStream("mergeCell without a ref in " & sheet.part)
          sheet.mergedCells.add parseCellRange(reference)
        elif token.localIs("conditionalFormatting"):
          let reference = token.attrString("sqref")
          if reference.len == 0:
            failStream("conditionalFormatting without sqref in " & sheet.part)
          var found = false
          for segment in reference.split(','):
            let cellRange = segment.strip
            if cellRange.len == 0:
              failStream("empty conditional formatting range in " & sheet.part)
            discard parseCellRange(cellRange)
            found = true
          if not found:
            failStream("conditionalFormatting without sqref in " & sheet.part)
          sheet.conditionalFormatting.add XlsxConditionalFormatting(
            sqref: reference)
          inConditionalFormatting = true
          formatIndex = sheet.conditionalFormatting.high
          ruleIndex = -1
          ruleElement = ""
          formulaIndex = -1
        elif inConditionalFormatting and token.localIs("cfRule"):
          sheet.conditionalFormatting[formatIndex].rules.add parseCfRule(
            token, sheet.part)
          ruleIndex = sheet.conditionalFormatting[formatIndex].rules.high
          ruleElement = ""
          formulaIndex = -1
        elif ruleIndex >= 0 and token.localIs("colorScale"):
          sheet.conditionalFormatting[formatIndex].rules[ruleIndex].colorScale =
            XlsxCfColorScale()
          ruleElement = "colorScale"
        elif ruleIndex >= 0 and token.localIs("dataBar"):
          sheet.conditionalFormatting[formatIndex].rules[ruleIndex].dataBar =
            parseCfDataBar(token)
          ruleElement = "dataBar"
        elif ruleIndex >= 0 and token.localIs("iconSet"):
          sheet.conditionalFormatting[formatIndex].rules[ruleIndex].iconSet =
            parseCfIconSet(token)
          ruleElement = "iconSet"
        elif ruleIndex >= 0 and token.localIs("cfvo"):
          let cfvo = parseCfvo(token)
          case ruleElement
          of "colorScale":
            sheet.conditionalFormatting[formatIndex].rules[ruleIndex].colorScale.cfvos.add cfvo
          of "dataBar":
            sheet.conditionalFormatting[formatIndex].rules[ruleIndex].dataBar.cfvos.add cfvo
          of "iconSet":
            sheet.conditionalFormatting[formatIndex].rules[ruleIndex].iconSet.cfvos.add cfvo
          else: discard
        elif ruleIndex >= 0 and token.localIs("color") and
             ruleElement in ["colorScale", "dataBar"]:
          let color = parseCfColor(token)
          if ruleElement == "colorScale":
            sheet.conditionalFormatting[formatIndex].rules[ruleIndex].colorScale.colors.add color
          else:
            sheet.conditionalFormatting[formatIndex].rules[ruleIndex].dataBar.color = color
        elif ruleIndex >= 0 and token.localIs("formula"):
          sheet.conditionalFormatting[formatIndex].rules[ruleIndex].formulas.add ""
          formulaIndex = sheet.conditionalFormatting[formatIndex].rules[
            ruleIndex].formulas.high
        elif ruleIndex >= 0 and ruleElement == "" and token.localIs("extLst"):
          sheet.conditionalFormatting[formatIndex].rules[ruleIndex].hasExtensions = true
          extensionDepth = 1
        elif token.localIs("dataValidations"):
          inDataValidations = true
        elif inDataValidations and token.localIs("dataValidation"):
          sheet.dataValidations.add parseDataValidation(token, sheet.part)
          validationIndex = sheet.dataValidations.high
          formulaField = ""
        elif inDataValidations and validationIndex >= 0 and
             token.localIs("formula1"):
          formulaField = "formula1"
        elif inDataValidations and validationIndex >= 0 and
             token.localIs("formula2"):
          formulaField = "formula2"
        elif inDataValidations and validationIndex >= 0 and
             token.localIs("extLst"):
          sheet.dataValidations[validationIndex].hasExtensions = true
        elif token.localIs("extLst"):
          sheet.hasExtensions = true
          extensionDepth = 1
        elif token.localIs("printOptions"):
          sheet.printOptions = some(parsePrintOptions(token))
        elif token.localIs("pageMargins"):
          sheet.pageMargins = some(parsePageMargins(token))
        elif token.localIs("pageSetup"):
          sheet.pageSetup = some(parsePageSetup(token, sheet.part))
        elif token.localIs("headerFooter"):
          inHeaderFooter = true
          headerFooter = parseHeaderFooter(token)
          headerField = ""
        elif inHeaderFooter and token.localIs("oddHeader"):
          headerField = "oddHeader"
        elif inHeaderFooter and token.localIs("oddFooter"):
          headerField = "oddFooter"
        elif inHeaderFooter and token.localIs("evenHeader"):
          headerField = "evenHeader"
        elif inHeaderFooter and token.localIs("evenFooter"):
          headerField = "evenFooter"
        elif inHeaderFooter and token.localIs("firstHeader"):
          headerField = "firstHeader"
        elif inHeaderFooter and token.localIs("firstFooter"):
          headerField = "firstFooter"
      of xtEnd:
        if extensionDepth > 0:
          if sparkField.len > 0 and token.localIs(sparkField):
            sparkField = ""
          elif token.localIs("sparkline"):
            sparklineIndex = -1
          elif token.localIs("sparklineGroup"):
            sparkGroupIndex = -1
            sparklineIndex = -1
          if token.localIs("extLst"): dec extensionDepth
        elif token.localIs("sheetPr"):
          inSheetPr = false
        elif token.localIs("cols"):
          inCols = false
        elif token.localIs("mergeCells"):
          inMerges = false
        elif token.localIs("sheetView"):
          if inView:
            sheet.views.add view
          inView = false
        elif token.localIs("sheetViews"):
          inViews = false
        elif token.localIs("filters"):
          inFilters = false
        elif token.localIs("customFilters"):
          inCustomFilters = false
        elif token.localIs("filterColumn"):
          inFilterColumn = false
          filterColumnIndex = -1
        elif token.localIs("autoFilter"):
          if inAutoFilter:
            sheet.autoFilter = some(filter)
          inAutoFilter = false
        elif inConditionalFormatting:
          if token.localIs("conditionalFormatting"):
            inConditionalFormatting = false
            formatIndex = -1
            ruleIndex = -1
            ruleElement = ""
            formulaIndex = -1
          elif token.localIs("cfRule"):
            ruleIndex = -1
            ruleElement = ""
            formulaIndex = -1
          elif token.localIs("colorScale") and ruleElement == "colorScale":
            ruleElement = ""
          elif token.localIs("dataBar") and ruleElement == "dataBar":
            ruleElement = ""
          elif token.localIs("iconSet") and ruleElement == "iconSet":
            ruleElement = ""
          elif formulaIndex >= 0 and token.localIs("formula"):
            formulaIndex = -1
        elif inDataValidations:
          if token.localIs("dataValidations"):
            inDataValidations = false
            validationIndex = -1
            formulaField = ""
          elif token.localIs("dataValidation"):
            validationIndex = -1
            formulaField = ""
          elif formulaField.len > 0 and token.localIs(formulaField):
            formulaField = ""
        elif inHeaderFooter:
          if token.localIs("headerFooter"):
            sheet.headerFooter = some(headerFooter)
            inHeaderFooter = false
            headerField = ""
          elif headerField.len > 0 and token.localIs(headerField):
            headerField = ""
      of xtText, xtCData:
        if headerField.len > 0 and token.text.len > 0:
          let text = token.text.sliceString
          case headerField
          of "oddHeader": headerFooter.oddHeader.add text
          of "oddFooter": headerFooter.oddFooter.add text
          of "evenHeader": headerFooter.evenHeader.add text
          of "evenFooter": headerFooter.evenFooter.add text
          of "firstHeader": headerFooter.firstHeader.add text
          of "firstFooter": headerFooter.firstFooter.add text
          else: discard
        elif inDataValidations and validationIndex >= 0 and
             formulaField.len > 0 and token.text.len > 0:
          let text = token.text.sliceString
          case formulaField
          of "formula1": sheet.dataValidations[validationIndex].formula1.add text
          of "formula2": sheet.dataValidations[validationIndex].formula2.add text
          else: discard
        elif extensionDepth > 0 and sparkGroupIndex >= 0 and
             sparklineIndex >= 0 and sparkField.len > 0 and
             token.text.len > 0:
          let text = token.text.sliceString
          case sparkField
          of "formula":
            sheet.sparklines[sparkGroupIndex].sparklines[
              sparklineIndex].formula.add text
          of "location":
            sheet.sparklines[sparkGroupIndex].sparklines[
              sparklineIndex].location.add text
          else: discard
        elif extensionDepth == 0 and formulaIndex >= 0 and token.text.len > 0:
          sheet.conditionalFormatting[formatIndex].rules[ruleIndex].formulas[
            formulaIndex].add token.text.sliceString
      else:
        discard

    if got == 0:
      break

  if tokenizer.next().kind == xtNeedMore:
    failStream("incomplete worksheet XML: " & sheet.part)

proc loadSheetMetadata*(reader: XlsxReader, sheet: XlsxStreamSheet) =
  ## Load worksheet metadata on demand. This reopens the worksheet ZIP entry
  ## and parses it in a bounded pass (skipping `sheetData` body bytes), so it
  ## does not keep a worksheet stream open and it does not depend on row
  ## iteration state. Tables, comments and drawings are also loaded from their
  ## related package parts.
  ##
  ## The call is idempotent: once metadata is loaded successfully, later calls
  ## return without re-reading or re-decompressing parts. If `readSheetMetadata`
  ## was `false`, this raises because deferred loading was not requested. If a
  ## load fails, the sheet state is reset and `metadataState` becomes
  ## `xmsError`; a later call may retry. Loading uses the reader's existing
  ## package (ZIP) handle; it is valid before iteration, after iteration, or
  ## without iterating, but not after `reader.close()`.
  ##
  ## Each load opens an independent ZIP/deflate stream; there is no guarantee of
  ## thread-safety for concurrent loads on the same reader or sheet.
  if reader == nil or sheet == nil:
    failStream("sheet metadata load requested for a nil reader/sheet")
  if reader.closed:
    failStream("cannot load sheet metadata from a closed reader")
  if sheet.reader != reader:
    failStream("sheet does not belong to this reader: " & sheet.name)
  case sheet.metadataState
  of xmsLoaded:
    return
  of xmsNotRequested:
    failStream("sheet metadata was not requested for this reader: " & sheet.name)
  of xmsDeferred, xmsError:
    discard
  resetSheetMetadata(sheet)
  try:
    reader.loadTables(sheet)
    reader.loadComments(sheet)
    reader.loadDrawings(sheet)
    reader.loadSheetMetadataInternal(sheet)
    sheet.metadataState = xmsLoaded
  except CatchableError:
    resetSheetMetadata(sheet)
    sheet.metadataState = xmsError
    raise

proc loadSheetMetadata*(sheet: XlsxStreamSheet) =
  ## Convenience overload; loads metadata using `sheet.reader`.
  if sheet == nil or sheet.reader == nil:
    failStream("sheet metadata load requested for a nil sheet/reader")
  loadSheetMetadata(sheet.reader, sheet)

proc metadataState*(sheet: XlsxStreamSheet): XlsxSheetMetadataState =
  ## Loading state of worksheet metadata for this sheet.
  if sheet == nil: xmsNotRequested else: sheet.metadataState

proc metadataLoaded*(sheet: XlsxStreamSheet): bool =
  ## Whether worksheet metadata has been loaded successfully.
  sheet != nil and sheet.metadataState == xmsLoaded

proc documentPropertyPart(reader: XlsxReader, suffix, fallback: string): string =
  ## Resolve a document-property part through package relationships, falling
  ## back to the conventional OPC name when the relationship is absent.
  for rel in reader.pkg.relationships():
    if rel.mode == tmInternal and rel.kind.endsWith(suffix) and
       rel.target.len > 0 and reader.pkg.hasPart(rel.target):
      return rel.target
  if reader.pkg.hasPart(fallback): fallback else: ""

proc propertyNodeText(node: XlsxSpandomNode): string =
  ## Concatenate decoded text from a property node and its descendants.
  if node == nil: return ""
  for child in node.children:
    if child.name.len == 0:
      result.add child.text
    else:
      result.add propertyNodeText(child)

proc customPropertyKind(localName: string): XlsxCustomPropertyType =
  case localName
  of "lpstr", "lpwstr": dpText
  of "i1", "i2", "i4", "i8", "int", "r4", "r8", "decimal": dpNumber
  of "bool": dpBoolean
  of "date", "filetime": dpDate
  else: dpText

proc parseCustomProperties(partName, xml: string): seq[XlsxCustomProperty] =
  var doc: XlsxXmlSpanDom
  try:
    doc = parseSpandom(xml)
  except CatchableError:
    failStream("invalid document properties XML: " & partName)
  for node in doc.root.children:
    if node.name.len == 0 or node.localName != "property":
      continue
    var item = XlsxCustomProperty(name: node.attrValue("name"))
    for valueNode in node.children:
      if valueNode.name.len == 0:
        continue
      item.kind = customPropertyKind(valueNode.localName)
      item.text = propertyNodeText(valueNode)
      case item.kind
      of dpNumber:
        try: item.number = parseFloat(item.text) except ValueError: discard
      of dpBoolean:
        item.boolean = item.text.toLowerAscii in ["1", "true"]
      else:
        discard
      break
    result.add item

proc readCoreProperties(partName, xml: string,
                        props: var XlsxDocumentProperties) =
  var doc: XlsxXmlSpanDom
  try:
    doc = parseSpandom(xml)
  except CatchableError:
    failStream("invalid core properties XML: " & partName)
  let root = doc.root
  props.title = propertyNodeText(root.findChild("title"))
  props.subject = propertyNodeText(root.findChild("subject"))
  props.creator = propertyNodeText(root.findChild("creator"))
  props.keywords = propertyNodeText(root.findChild("keywords"))
  props.description = propertyNodeText(root.findChild("description"))
  props.lastModifiedBy = propertyNodeText(root.findChild("lastModifiedBy"))
  let createdText = propertyNodeText(root.findChild("created"))
  if createdText.len > 0:
    try: props.created = parseIsoDateTime(createdText); props.hasCreated = true
    except CatchableError: discard
  let modifiedText = propertyNodeText(root.findChild("modified"))
  if modifiedText.len > 0:
    try: props.modified = parseIsoDateTime(modifiedText); props.hasModified = true
    except CatchableError: discard
  props.category = propertyNodeText(root.findChild("category"))
  props.contentStatus = propertyNodeText(root.findChild("contentStatus"))

proc readAppProperties(partName, xml: string,
                       props: var XlsxDocumentProperties) =
  var doc: XlsxXmlSpanDom
  try:
    doc = parseSpandom(xml)
  except CatchableError:
    failStream("invalid extended properties XML: " & partName)
  let root = doc.root
  props.application = propertyNodeText(root.findChild("Application"))
  props.manager = propertyNodeText(root.findChild("Manager"))
  props.company = propertyNodeText(root.findChild("Company"))

proc loadDocumentProperties(reader: XlsxReader) =
  let corePart = reader.documentPropertyPart("/metadata/core-properties",
                                             "docProps/core.xml")
  if corePart.len > 0:
    readCoreProperties(corePart, reader.pkg.readPart(corePart),
                       reader.properties)
  let appPart = reader.documentPropertyPart("/extended-properties",
                                            "docProps/app.xml")
  if appPart.len > 0:
    readAppProperties(appPart, reader.pkg.readPart(appPart), reader.properties)
  let customPart = reader.documentPropertyPart("/custom-properties",
                                               "docProps/custom.xml")
  if customPart.len > 0:
    reader.properties.custom = parseCustomProperties(customPart,
      reader.pkg.readPart(customPart))

proc openReader*(path: string, options = defaultReaderOptions()): XlsxReader =
  ## Open `path` for streaming reads without loading whole worksheets.
  ## `options` selects how `sharedStrings.xml` is stored and decoded.
  when defined(xlsxProfile):
    let tOpen = getMonoTime()
  result = XlsxReader(options: options)
  profTime(openPackageNs):
    result.pkg = openPackage(path, password = options.password)
  try:
    var workbookPart = ""
    for rel in result.pkg.relationships():
      if rel.mode == tmInternal and rel.kind.endsWith("/officeDocument"):
        workbookPart = rel.target
        break
    if workbookPart.len == 0:
      if result.pkg.hasPart("xl/workbook.xml"):
        workbookPart = "xl/workbook.xml"
      else:
        failStream("workbook relationship not found")

    profTime(workbookParseNs):
      let
        workbookXml = result.pkg.readPart(workbookPart)
        rels = result.pkg.relationships(workbookPart)
      var date1904 = false
      for item in parseWorkbookSheets(workbookXml, date1904,
                                      result.definedNames,
                                      result.workbookProtection):
        result.sheets.add XlsxStreamSheet(
          name: item.name,
          part: relationshipTarget(rels, item.rid, "/worksheet"),
          index: result.sheets.len,
          visibility: item.visibility,
          reader: result
        )
      result.attachPrintSettings()
      result.date1904 = date1904
    profTime(loadStylesNs):
      result.loadStyles(workbookPart)
    profTime(loadSharedStringsNs):
      result.loadSharedStrings(workbookPart)
    when defined(xlsxProfile):
      gXlsxProfile.sharedStringsCount = int64(result.sharedStringCount)
    if result.options.readDocumentProperties:
      profTime(loadDocPropsNs):
        result.loadDocumentProperties()
    if result.options.readSheetMetadata and not result.options.deferSheetMetadata:
      for sheet in result.sheets:
        profTime(loadTablesNs):
          result.loadTables(sheet)
        profTime(loadCommentsNs):
          result.loadComments(sheet)
        profTime(loadDrawingsNs):
          result.loadDrawings(sheet)
        profTime(loadMetadataNs):
          result.loadSheetMetadataInternal(sheet)
        sheet.metadataState = xmsLoaded
    elif result.options.readSheetMetadata and result.options.deferSheetMetadata:
      for sheet in result.sheets:
        sheet.metadataState = xmsDeferred
    else:
      for sheet in result.sheets:
        sheet.metadataState = xmsNotRequested
    when defined(xlsxProfile):
      gXlsxProfile.openTotalNs += (getMonoTime() - tOpen).inNanoseconds
  except CatchableError:
    result.cleanupSharedStrings()
    result.pkg.close()
    raise

proc close*(reader: XlsxReader) =
  ## Release the underlying package mapping and mmap temporary file.
  ## Calls after this one are undefined.
  if reader == nil or reader.closed:
    return
  reader.cleanupSharedStrings()
  reader.pkg.close()
  reader.closed = true

proc count*(reader: XlsxReader): int {.inline.} =
  ## Number of worksheets.
  reader.sheets.len

iterator sheets*(reader: XlsxReader): XlsxStreamSheet =
  ## Iterate over all worksheets in workbook order.
  for sheet in reader.sheets:
    yield sheet

iterator sheetNames*(reader: XlsxReader): string =
  ## Iterate over worksheet names in workbook order.
  for sheet in reader.sheets:
    yield sheet.name

proc sheet*(reader: XlsxReader, name: string): XlsxStreamSheet =
  ## Return the worksheet named `name`.
  for candidate in reader.sheets:
    if candidate.name == name:
      return candidate
  failStream("sheet not found: " & name)

proc sheet*(reader: XlsxReader, index: int): XlsxStreamSheet =
  ## Return the worksheet at `index`; negative indices count from the end.
  let normalized = if index < 0: reader.sheets.len + index else: index
  if normalized < 0 or normalized >= reader.sheets.len:
    failStream("sheet index out of range: " & $index)
  reader.sheets[normalized]

proc definedNamesFor*(sheet: XlsxStreamSheet): seq[XlsxDefinedName] =
  ## Defined names visible from `sheet`: workbook-scoped names plus names whose
  ## `localSheetId` points at this worksheet.
  for item in sheet.reader.definedNames:
    if item.sheetIndex == -1 or item.sheetIndex == sheet.index:
      result.add item

proc buildRow(index: int, cells: var seq[XlsxStreamCell], maxCol: int,
              hidden: bool, outlineLevel: int,
              collapsed: bool): XlsxStreamRow =
  result.index = index
  result.number = index + 1
  result.hidden = hidden
  result.outlineLevel = outlineLevel
  result.collapsed = collapsed
  if maxCol >= 0:
    result.cells = newSeq[XlsxStreamCell](maxCol + 1)
    for col in 0 .. maxCol:
      if col < cells.len and cells[col].kind != sctEmpty:
        result.cells[col] = cells[col]
      else:
        result.cells[col] = XlsxStreamCell(
          col: col,
          reference: cellRef(index, col),
          kind: sctEmpty,
          style: -1,
          sharedIndex: -1
        )

proc emptyStreamCell(col, rowIndex: int): XlsxStreamCell {.inline.} =
  XlsxStreamCell(col: col, reference: cellRef(rowIndex, col), kind: sctEmpty,
                 style: -1, sharedIndex: -1)

proc ensureCellBuf(cells: var seq[XlsxStreamCell], col, rowIndex: int) {.inline.} =
  if col >= cells.len:
    let old = cells.len
    cells.setLen(col + 1)
    for i in old .. col:
      cells[i] = emptyStreamCell(i, rowIndex)

proc resetCellBuf(cells: var seq[XlsxStreamCell], rowIndex, maxCol: int) {.inline.} =
  if maxCol >= 0:
    let limit = min(maxCol, cells.high)
    for i in 0 .. limit:
      cells[i] = emptyStreamCell(i, rowIndex)

proc storeCell(sheet: XlsxStreamSheet, cells: var seq[XlsxStreamCell],
               rowIndex, col: int, refText: string, kind: XlsxStreamCellType,
               value, formula: string, formulaType: XlsxStreamFormulaType,
               formulaRef: string, sharedIndex, style: int,
               inlineRiches: RichTexts) =
  var finalKind = kind
  var finalValue = value
  var finalRiches = inlineRiches
  if value.len == 0 and formulaType == sftNone:
    finalKind = sctEmpty
    finalRiches = @[]
  elif finalKind == sctSharedString and value.len > 0:
    let index = try:
      parseInt(value)
    except ValueError:
      failStream("invalid shared string index in " & refText & ": " & value)
    if index < 0 or index >= sheet.reader.sharedStringCount:
      failStream("shared string index out of range in " & refText & ": " & value)
    finalValue = sheet.reader.sharedStringAt(index)
    finalRiches = sheet.reader.sharedStringRiches(index)
  elif finalKind == sctNumber and finalValue.len > 0 and style >= 0 and
       style < sheet.reader.styleIsDate.len and sheet.reader.styleIsDate[style]:
    finalKind = sctDate
  ensureCellBuf(cells, col, rowIndex)
  cells[col] = XlsxStreamCell(
    col: col,
    reference: refText,
    kind: finalKind,
    value: finalValue,
    formula: formula,
    formulaType: formulaType,
    formulaRef: formulaRef,
    sharedIndex: sharedIndex,
    style: style,
    riches: finalRiches,
    date1904: sheet.reader.date1904
  )

iterator rows*(sheet: XlsxStreamSheet): XlsxStreamRow =
  ## Stream worksheet rows in document order.
  ##
  ## Cells hold decoded values; missing columns are `sctEmpty` placeholders.
  ## Missing row numbers produce empty rows with no cells.
  var
    stream = sheet.reader.pkg.openPartStream(sheet.part)
    tokenizer = newXmlTokenizer()
    buffer: array[ChunkSize, byte]
    inSheetData = false
    inRow = false
    inCell = false
    inValue = false
    inFormula = false
    inInline = false
    inlineState = newRichTextState()
    rowIndex = 0
    nextRow = 0
    rowHidden = false
    rowOutline = -1
    rowCollapsed = false
    lastCol = -1
    maxColSeen = -1
    bufHighWater = -1
    col = 0
    refText = ""
    kind = sctNumber
    value = ""
    formula = ""
    formulaType = sftNone
    formulaRef = ""
    sharedIndex = -1
    inlineText = ""
    style = -1
    cells: seq[XlsxStreamCell] = @[]
    sharedMasters = initTable[int, tuple[formula, reference: string]]()
    running = true

  when defined(xlsxProfile):
    var profZipNs: int64 = 0
    var profLoopNs: int64 = 0
  while running:
    when defined(xlsxProfile):
      let tz0 = getMonoTime()
    let got = stream.read(buffer)
    when defined(xlsxProfile):
      profZipNs += (getMonoTime() - tz0).inNanoseconds
      let tl0 = getMonoTime()
    if got > 0:
      tokenizer.addChunk(buffer.toOpenArray(0, got - 1))
    else:
      tokenizer.addChunk([], final = true)

    while running:
      let token = tokenizer.next()
      case token.kind
      of xtNeedMore: break
      of xtEof: running = false
      else: discard
      if not running:
        break

      if inInline:
        token.observeRichToken(inlineState, inlineText)

      case token.kind
      of xtStart:
        if token.localIs("sheetData"):
          inSheetData = true
        elif inSheetData and token.localIs("row"):
          rowIndex = token.attrInt("r", nextRow + 1) - 1
          if rowIndex < 0 or rowIndex >= MaxRows:
            failStream("row index outside Excel limits: " & $rowIndex)
          if rowIndex > nextRow:
            for gap in nextRow ..< rowIndex:
              when defined(xlsxProfile):
                inc gXlsxProfile.rowsCount
              yield XlsxStreamRow(index: gap, number: gap + 1, cells: @[])
          rowHidden = token.attrBool("hidden", false)
          rowOutline = token.attrInt("outlineLevel", -1)
          rowCollapsed = token.attrBool("collapsed", false)
          nextRow = rowIndex + 1
          inRow = true
          resetCellBuf(cells, rowIndex, bufHighWater)
          lastCol = -1
          maxColSeen = -1
          bufHighWater = -1
        elif inRow and token.localIs("c"):
          inCell = true
          let rSlice = token.attrSlice("r")
          refText.setLen(0)
          value.setLen(0)
          formula.setLen(0)
          formulaType = sftNone
          formulaRef = ""
          sharedIndex = -1
          inlineText.setLen(0)
          inlineState = newRichTextState()
          style = token.attrInt("s", -1)
          kind = parseCellKindSlice(token.attrSlice("t"))
          if rSlice.len > 0:
            col = parseCellRefSlice(rSlice).col
            addSlice(refText, rSlice)
          else:
            col = lastCol + 1
          if col < 0 or col >= MaxCols:
            failStream("column index outside Excel limits: " & $col)
          lastCol = col
          if col > maxColSeen: maxColSeen = col
        elif inCell and token.localIs("v"):
          inValue = true
          value.setLen(0)
        elif inCell and token.localIs("f"):
          inFormula = true
          formula.setLen(0)
          let typeText = token.attrString("t").toLowerAscii
          formulaType =
            case typeText
            of "", "normal": sftNormal
            of "shared": sftShared
            of "array": sftArray
            else: failStream("unsupported formula type in cell " & refText &
                             ": " & typeText)
          formulaRef = token.attrString("ref")
          sharedIndex = token.attrInt("si", -1)
        elif inCell and token.localIs("is"):
          inInline = true
          inlineText.setLen(0)
          inlineState.runs.setLen(0)
          inlineState.runText.setLen(0)
          inlineState.inRun = false
          inlineState.inProperties = false
          inlineState.inText = false
          inlineState.phoneticDepth = 0
          inlineState.hasRuns = false
          inlineState.runFont = default(Font)
      of xtEnd:
        if token.localIs("is") and inInline:
          inInline = false
        elif token.localIs("v") and inValue:
          inValue = false
        elif token.localIs("f") and inFormula:
          inFormula = false
          let effectiveRef = if refText.len > 0: refText else: cellRef(rowIndex, col)
          if formulaType == sftShared:
            if sharedIndex < 0:
              failStream("shared formula without si in " & effectiveRef)
            if formulaRef.len > 0 or formula.len > 0:
              # The first cell of a shared group carries the master formula.
              if formulaRef.len == 0:
                formulaRef = effectiveRef
              sharedMasters[sharedIndex] = (
                formula: formula,
                reference: formulaRef
              )
            elif sharedMasters.hasKey(sharedIndex):
              let master = sharedMasters[sharedIndex]
              formula = translateSharedFormula(master.formula, master.reference,
                                               effectiveRef)
              formulaRef = master.reference
            else:
              failStream("shared formula master not found for si=" &
                         $sharedIndex & " in " & effectiveRef)
        elif token.localIs("c") and inCell:
          let effectiveRef = if refText.len > 0: refText else: cellRef(rowIndex, col)
          sheet.storeCell(cells, rowIndex, col, effectiveRef, kind,
            (if kind == sctInlineStr: inlineText else: value), formula,
            formulaType, formulaRef, sharedIndex, style, inlineState.runs)
          if col > maxColSeen: maxColSeen = col
          if maxColSeen > bufHighWater: bufHighWater = maxColSeen
          inCell = false
          when defined(xlsxProfile):
            inc gXlsxProfile.cellsCount
        elif token.localIs("row") and inRow:
          when defined(xlsxProfile):
            inc gXlsxProfile.rowsCount
          yield buildRow(rowIndex, cells, maxColSeen, rowHidden, rowOutline, rowCollapsed)
          inRow = false
        elif token.localIs("sheetData"):
          inSheetData = false
      of xtText, xtCData:
        if inValue:
          addSlice(value, token.text)
        elif inFormula:
          addSlice(formula, token.text)
      else:
        discard

    when defined(xlsxProfile):
      profLoopNs += (getMonoTime() - tl0).inNanoseconds
    if got == 0:
      break

  when defined(xlsxProfile):
    gXlsxProfile.rowsZipReadNs += profZipNs
    gXlsxProfile.rowsTokenizeNs += profLoopNs
    gXlsxProfile.rowsTotalNs += profZipNs + profLoopNs

  if tokenizer.next().kind == xtNeedMore:
    failStream("incomplete worksheet XML: " & sheet.part)
