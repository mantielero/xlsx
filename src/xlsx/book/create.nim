#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

## Minimal OOXML package writer for `newWorkbook`.
##
## Writes a valid one-sheet `.xlsx` from scratch so the editor can open it and
## then add sheets and cells. The emitted parts mirror a minimal workbook created
## by the streaming writer (content types, package/workbook relationships, an
## empty worksheet, the default styles, and the two document-property parts).

import std/strutils
import ../zipwriter

const
  XmlHeader = "<?xml version=\"1.0\" encoding=\"UTF-8\" ?>\n"
  MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  RelNs = "http://schemas.openxmlformats.org/package/2006/relationships"
  DocRelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

  ContentTypesXml = XmlHeader &
    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" &
    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" &
    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" &
    "<Override PartName=\"/xl/workbook.xml\" ContentType=\"__MAIN_TYPE__\"/>" &
    "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" &
    "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" &
    "<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/>" &
    "<Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.extended-properties+xml\"/>" &
    "</Types>"

  PackageRelsXml = XmlHeader &
    "<Relationships xmlns=\"" & RelNs & "\">" &
    "<Relationship Id=\"rId1\" Type=\"" & DocRelNs & "/officeDocument\" Target=\"xl/workbook.xml\"/>" &
    "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/>" &
    "<Relationship Id=\"rId3\" Type=\"" & DocRelNs & "/extended-properties\" Target=\"docProps/app.xml\"/>" &
    "</Relationships>"

  WorkbookXml = XmlHeader &
    "<workbook xmlns=\"" & MainNs & "\" xmlns:r=\"" & DocRelNs & "\">" &
    "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" &
    "<calcPr calcId=\"124519\" fullCalcOnLoad=\"1\"/>" &
    "</workbook>"

  WorkbookRelsXml = XmlHeader &
    "<Relationships xmlns=\"" & RelNs & "\">" &
    "<Relationship Id=\"rId1\" Type=\"" & DocRelNs & "/worksheet\" Target=\"worksheets/sheet1.xml\"/>" &
    "<Relationship Id=\"rId2\" Type=\"" & DocRelNs & "/styles\" Target=\"styles.xml\"/>" &
    "</Relationships>"

  StylesXml = XmlHeader &
    "<styleSheet xmlns=\"" & MainNs & "\">" &
    "<fonts count=\"1\"><font/></fonts>" &
    "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill>" &
    "<fill><patternFill patternType=\"none\"/></fill></fills>" &
    "<borders count=\"1\"><border/></borders>" &
    "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs>" &
    "</styleSheet>"

  CoreXml = XmlHeader &
    "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" " &
    "xmlns:dc=\"http://purl.org/dc/elements/1.1/\" " &
    "xmlns:dcterms=\"http://purl.org/dc/terms/\" " &
    "xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">" &
    "<dc:creator>xlsx</dc:creator><cp:lastModifiedBy>xlsx</cp:lastModifiedBy>" &
    "</cp:coreProperties>"

  AppXml = XmlHeader &
    "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\">" &
    "<Application>xlsx</Application></Properties>"

proc emptySheetXml*(): string =
  ## An empty worksheet part the editor can split at `<sheetData>`.
  XmlHeader & "<worksheet xmlns=\"" & MainNs & "\"><sheetData></sheetData></worksheet>"

type
  XlContainerKind* = enum
    ## The OOXML spreadsheet package flavour.
    xckXlsx  ## `.xlsx` — plain workbook
    xckXlsm  ## `.xlsm` — macro-enabled workbook
    xckXltx  ## `.xltx` — template
    xckXltm  ## `.xltm` — macro-enabled template

proc mainContentType*(kind: XlContainerKind): string =
  ## The workbook main-part content type for a container kind.
  case kind
  of xckXlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
  of xckXlsm: "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
  of xckXltx: "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml"
  of xckXltm: "application/vnd.ms-excel.template.macroEnabled.main+xml"

proc writeMinimalPackage*(path: string, sheetName = "Sheet1",
                          kind = xckXlsx) =
  ## Write a minimal one-sheet workbook to `path`.
  var workbookXml = WorkbookXml
  if sheetName != "Sheet1":
    workbookXml = workbookXml.replace("name=\"Sheet1\"", "name=\"" & sheetName & "\"")
  let contentTypes = ContentTypesXml.replace("__MAIN_TYPE__", mainContentType(kind))
  let writer = openZipWriter(path)
  try:
    writer.addEntry("[Content_Types].xml", contentTypes)
    writer.addEntry("_rels/.rels", PackageRelsXml)
    writer.addEntry("xl/workbook.xml", workbookXml)
    writer.addEntry("xl/_rels/workbook.xml.rels", WorkbookRelsXml)
    writer.addEntry("xl/worksheets/sheet1.xml", emptySheetXml())
    writer.addEntry("xl/styles.xml", StylesXml)
    writer.addEntry("docProps/core.xml", CoreXml)
    writer.addEntry("docProps/app.xml", AppXml)
    writer.close()
  except CatchableError:
    writer.abort()
    raise
