#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Open Packaging Conventions layer for OOXML packages.
##
## The package is a ZIP archive whose parts are identified by OPC part names.
## `openPackage` reads `[Content_Types].xml` and every `.rels` part, but leaves
## all other parts as raw bytes: call `readPart` only for the parts you need.
## Relationships are resolved relative to their source part, so consumers do
## not need to repeat path resolution for every sheet or style reference.
##
## Small XML parts are parsed with `std/xmlparser` as an initial bridge; the
## DOM-free tokenizer planned in task 1.4 will replace that dependency later.

import std/[os, strtabs, strutils, tables, tempfiles, xmlparser, xmltree]
import ./zipio
import ./zipwriter
import ./cfb
import ./offcrypto
export zipio, zipwriter

runnableExamples:
  import std/[os, strutils]
  let pkg = openPackage("examples/files/data.xlsx")
  doAssert pkg.hasPart("xl/workbook.xml")
  let workbookType = pkg.part("xl/workbook.xml").contentType
  doAssert workbookType.startsWith("application/vnd.openxmlformats-officedocument")
  doAssert pkg.readPart("xl/workbook.xml").len > 0
  pkg.close()

type
  XlsxOpcError* = object of CatchableError
    ## Base error for malformed OPC packages.

  XlsxOpcFormatError* = object of XlsxOpcError
    ## A required OPC part is missing or malformed.

  XlsxTargetMode* = enum
    ## Whether a relationship points inside the package or outside it.
    tmInternal
    tmExternal

  XlsxOpcPart* = object
    ## A ZIP entry interpreted as an OPC part.
    name*: string
      ## Normalized part name without a leading slash.
    contentType*: string
      ## Declared content type, or `application/octet-stream` when unknown.
    size*: int
      ## Uncompressed size in bytes.

  XlsxRelationship* = object
    ## One `<Relationship>` element.
    id*: string
      ## The `Id` used by `r:id` attributes in the source part.
    kind*: string
      ## The `Type` URI.
    target*: string
      ## Resolved internal part name, or the original URI for external targets.
    mode*: XlsxTargetMode
      ## Internal or external target.

  XlsxOpcPackage* = ref object
    zip: XlsxZipArchive
    parts: seq[XlsxOpcPart]
    byName: Table[string, int]
    defaults: Table[string, string]
    overrides: Table[string, string]
    overrideNames: Table[string, string]
    rels: Table[string, seq[XlsxRelationship]]
    dirty: Table[string, string]
    dirtyNames: Table[string, string]
    path: string
    limits: XlsxZipLimits
    tempPath: string
    password: string

const
  contentTypesPart = "[Content_Types].xml"
  packageRelsPart = "_rels/.rels"
  defaultContentType = "application/octet-stream"

proc failOpc(message: string) {.noreturn.} =
  raise newException(XlsxOpcFormatError, message)

proc asciiLower(value: string): string =
  result = newString(value.len)
  for i, c in value:
    result[i] = (if c >= 'A' and c <= 'Z': chr(ord(c) + 32) else: c).char

proc localName(tag: string): string =
  let colon = tag.find(':')
  if colon >= 0: tag[colon + 1 .. ^1] else: tag

proc attribute(node: XmlNode, name: string): string =
  for key, value in node.attrs:
    if localName(key) == name:
      return value
  failOpc("OPC element <" & node.tag & "> has no " & name & " attribute")

proc optionalAttribute(node: XmlNode, name: string): string =
  for key, value in node.attrs:
    if localName(key) == name:
      return value
  ""

proc childNodes(node: XmlNode): seq[XmlNode] =
  for child in node:
    if child.kind == xnElement:
      result.add child

proc normalizePartName(raw: string, what: string): string =
  ## Resolve `.` and `..` segments and reject unsafe OPC names.
  if raw.len == 0:
    failOpc("empty " & what)
  var value = raw
  if value.startsWith("/"):
    value = value[1 .. ^1]
  if value.len == 0:
    failOpc("root is not a valid " & what)
  if '\\' in value or '?' in value or '#' in value:
    failOpc("unsafe characters in " & what & ": " & raw)
  var i = 0
  while i < value.len:
    let b = byte(value[i])
    if b < 0x20 or b == 0x7f:
      failOpc("control character in " & what & ": " & raw)
    if value[i] == '%':
      if i + 2 >= value.len or value[i + 1] notin HexDigits or
         value[i + 2] notin HexDigits:
        failOpc("malformed percent escape in " & what & ": " & raw)
      inc i, 3
    else:
      inc i

  var segments: seq[string]
  for segment in value.split("/"):
    if segment.len == 0 or segment == ".":
      continue
    if segment == "..":
      if segments.len == 0:
        failOpc("relative path escapes the package: " & raw)
      segments.setLen(segments.len - 1)
    else:
      segments.add segment
  if segments.len == 0:
    failOpc("empty " & what)
  result = segments.join("/")

proc resolveTarget*(sourcePart, target: string): string =
  ## Resolve an internal relationship `target` against `sourcePart`.
  ## A leading slash means the target is relative to the package root.
  if target.startsWith("/"):
    return normalizePartName(target, "relationship target")
  if sourcePart.len == 0:
    return normalizePartName(target, "relationship target")
  let slash = sourcePart.rfind('/')
  let base = if slash < 0: "" else: sourcePart[0 ..< slash]
  let combined = if base.len == 0: target else: base & "/" & target
  normalizePartName(combined, "relationship target")

proc sourceOfRelsPart(name: string): string =
  ## Derive the source part of a `_rels` part name.
  if name == packageRelsPart:
    return ""
  let marker = "/_rels/"
  let index = name.rfind(marker)
  if index < 0 or not name.endsWith(".rels"):
    failOpc("invalid relationships part name: " & name)
  let directory = name[0 ..< index]
  let file = name[index + marker.len .. ^1]
  let partFile = file[0 ..< file.len - 5]
  if partFile.len == 0:
    failOpc("invalid relationships part name: " & name)
  if directory.len == 0: partFile else: directory & "/" & partFile

proc parseContentTypes(xml: string, defaults, overrides,
                       overrideNames: var Table[string, string]) =
  let root = parseXml(xml, {})
  if localName(root.tag) != "Types":
    failOpc("[Content_Types].xml root is not <Types>")
  var count = 0
  for node in root.childNodes:
    inc count
    if count > 10000:
      raise newException(XlsxZipLimitError,
        "too many content type rules in [Content_Types].xml")
    case localName(node.tag)
    of "Default":
      let extension = asciiLower(attribute(node, "Extension"))
      if extension.len == 0 or extension.contains("/"):
        failOpc("invalid Default extension in [Content_Types].xml")
      defaults[extension] = attribute(node, "ContentType")
    of "Override":
      let name = normalizePartName(attribute(node, "PartName"),
                                   "content type override")
      overrides[asciiLower(name)] = attribute(node, "ContentType")
      overrideNames[asciiLower(name)] = name
    else:
      discard

proc parseRelationships(xml, sourcePart: string): seq[XlsxRelationship] =
  let root = parseXml(xml, {})
  if localName(root.tag) != "Relationships":
    failOpc("relationships root is not <Relationships> for: " & sourcePart)
  for node in root.childNodes:
    if localName(node.tag) != "Relationship":
      continue
    if result.len >= 10000:
      raise newException(XlsxZipLimitError,
        "too many relationships for: " & sourcePart)
    let id = attribute(node, "Id")
    if id.len == 0:
      failOpc("relationship without an Id for: " & sourcePart)
    for existing in result:
      if existing.id == id:
        failOpc("duplicate relationship Id: " & id)
    let mode = case optionalAttribute(node, "TargetMode")
      of "External": tmExternal
      else: tmInternal
    let rawTarget = attribute(node, "Target")
    result.add XlsxRelationship(
      id: id,
      kind: attribute(node, "Type"),
      target: (if mode == tmExternal: rawTarget
               else: resolveTarget(sourcePart, rawTarget)),
      mode: mode
    )

proc contentTypeFor(pkg: XlsxOpcPackage, name: string): string =
  let lowered = asciiLower(name)
  if pkg.overrides.hasKey(lowered):
    return pkg.overrides[lowered]
  let dot = name.rfind('.')
  if dot >= 0:
    let extension = asciiLower(name[dot + 1 .. ^1])
    if pkg.defaults.hasKey(extension):
      return pkg.defaults[extension]
  defaultContentType

proc loadPackage(pkg: XlsxOpcPackage, path: string, limits: XlsxZipLimits,
                   password: string) =
  pkg.path = path
  pkg.limits = limits
  pkg.password = password
  pkg.parts.setLen(0)
  pkg.byName.clear()
  pkg.defaults.clear()
  pkg.overrides.clear()
  pkg.overrideNames.clear()
  pkg.rels.clear()
  pkg.dirty.clear()
  pkg.dirtyNames.clear()
  let zipPath =
    if isCfbFile(path):
      let decrypted = decryptEncryptedPackage(path, password)
      let (cfile, tmpPath) = createTempFile("xl-decrypted-", ".xlsx")
      close(cfile)
      pkg.tempPath = tmpPath
      writeFile(tmpPath, cast[string](decrypted))
      tmpPath
    else:
      path
  try:
    pkg.zip = openZip(zipPath, limits)
    if not pkg.zip.hasEntry(contentTypesPart):
      failOpc("OPC package has no " & contentTypesPart)
    parseContentTypes(pkg.zip.readEntry(contentTypesPart),
                       pkg.defaults, pkg.overrides, pkg.overrideNames)

    for entry in pkg.zip.entries:
      if entry.kind != zkFile:
        continue
      if entry.name == contentTypesPart or entry.name.endsWith(".rels"):
        continue
      let name = normalizePartName(entry.name, "part name")
      let lowered = asciiLower(name)
      if lowered in pkg.byName:
        failOpc("duplicate OPC part: " & name)
      pkg.byName[lowered] = pkg.parts.len
      pkg.parts.add XlsxOpcPart(
        name: name,
        contentType: pkg.contentTypeFor(name),
        size: entry.uncompressedSize
      )

    for entry in pkg.zip.entries:
      if entry.kind != zkFile or not entry.name.endsWith(".rels"):
        continue
      let source = sourceOfRelsPart(entry.name)
      pkg.rels[asciiLower(source)] =
        parseRelationships(pkg.zip.readEntry(entry.name), source)
  except CatchableError:
    if pkg.zip != nil:
      pkg.zip.close()
    if pkg.tempPath.len > 0:
      removeFile(pkg.tempPath)
      pkg.tempPath = ""
    raise

proc openPackage*(path: string, limits = defaultZipLimits(),
                   password = ""): XlsxOpcPackage =
  ## Open `path`, parse its content types and relationships, and index parts.
  ## When `path` is an MS-OFFCRYPTO Agile encrypted package, `password` is used
  ## to decrypt it before reading the ZIP contents.
  result = XlsxOpcPackage()
  result.loadPackage(path, limits, password)

proc close*(pkg: XlsxOpcPackage) =
  ## Release the underlying memory mapping. Calls after this one are undefined.
  pkg.zip.close()
  if pkg.tempPath.len > 0:
    removeFile(pkg.tempPath)
    pkg.tempPath = ""

proc count*(pkg: XlsxOpcPackage): int {.inline.} =
  ## Number of parts, excluding `[Content_Types].xml` and `.rels` parts.
  pkg.parts.len

iterator parts*(pkg: XlsxOpcPackage): XlsxOpcPart =
  ## Iterate over all non-relationships parts.
  for part in pkg.parts:
    yield part

proc hasPart*(pkg: XlsxOpcPackage, name: string): bool {.inline.} =
  ## Whether `name` is present. Names are compared case-insensitively.
  asciiLower(name) in pkg.byName

proc part*(pkg: XlsxOpcPackage, name: string): XlsxOpcPart =
  ## Return metadata for `name` or raise `XlsxOpcFormatError`.
  let index = pkg.byName.getOrDefault(asciiLower(name), -1)
  if index < 0:
    failOpc("OPC part not found: " & name)
  pkg.parts[index]

proc readPart*(pkg: XlsxOpcPackage, name: string): string =
  ## Return the current bytes of `name`, including unsaved edits.
  let lowered = asciiLower(name)
  if lowered in pkg.dirty:
    return pkg.dirty[lowered]
  pkg.zip.readEntry(name)

proc readPart*(pkg: XlsxOpcPackage, part: XlsxOpcPart): string =
  ## Return the raw bytes of `part`.
  pkg.zip.readEntry(part.name)

proc openPartStream*(pkg: XlsxOpcPackage, name: string): XlsxZipReader =
  ## Stream the raw bytes of `name` without inflating the whole part first.
  if not pkg.zip.hasEntry(name):
    failOpc("OPC part not found: " & name)
  pkg.zip.openEntry(name)

proc relationships*(pkg: XlsxOpcPackage, sourcePart = ""): seq[XlsxRelationship] =
  ## Relationships owned by `sourcePart`; the empty name means the package.
  pkg.rels.getOrDefault(asciiLower(sourcePart))

proc markDirty*(pkg: XlsxOpcPackage, name, content: string) =
  ## Replace the bytes of a part (existing or newly added). Applied by `save`.
  let lowered = asciiLower(name)
  pkg.dirty[lowered] = content
  pkg.dirtyNames[lowered] = name

proc isDirty*(pkg: XlsxOpcPackage, name: string): bool {.inline.} =
  ## Whether `name` has unsaved changes.
  asciiLower(name) in pkg.dirty

proc save*(pkg: XlsxOpcPackage, path: string) =
  ## Save to `path`, then reload from the result.
  ##
  ## Clean entries are copied as compressed bytes without inflation or
  ## recompression; only dirty parts are serialized again. Saving to the same
  ## path uses a temporary file so the source memory mapping stays valid until
  ## it is closed.
  let samePath = path == pkg.path
  let target = if samePath: path & ".xl-tmp" else: path
  let writer = openZipWriter(target)
  try:
    for entry in pkg.zip.entries:
      if entry.kind == zkDirectory:
        writer.addEntry(entry.name, "", stored = true)
        continue
      let lowered = asciiLower(entry.name)
      if pkg.dirty.hasKey(lowered):
        writer.addEntry(entry.name, pkg.dirty[lowered])
      else:
        writer.addRaw(entry.name, pkg.zip.rawEntryData(entry.name),
                      entry.crc32, entry.uncompressedSize)
    # Write parts that were added since the package was opened.
    var written = initTable[string, bool]()
    for entry in pkg.zip.entries:
      written[asciiLower(entry.name)] = true
    for lowered, content in pkg.dirty:
      if not written.hasKey(lowered):
        writer.addEntry(pkg.dirtyNames[lowered], content)
    writer.close()
  except CatchableError:
    writer.abort()
    removeFile(target)
    raise

  pkg.zip.close()
  if samePath:
    try:
      removeFile(path)
    except IOError:
      discard
    moveFile(target, path)
  pkg.loadPackage(path, pkg.limits, pkg.password)

# ----------------------------------------------------------------------------
# Adding parts and relationships
# ----------------------------------------------------------------------------

proc serializeContentTypes(pkg: XlsxOpcPackage): string =
  ## Rebuild `[Content_Types].xml` from the package's defaults and overrides.
  result = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" &
    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
  for ext, ct in pkg.defaults:
    result.add "<Default Extension=\"" & ext & "\" ContentType=\"" & ct & "\"/>"
  for lowered, ct in pkg.overrides:
    let name = pkg.overrideNames.getOrDefault(lowered, lowered)
    result.add "<Override PartName=\"/" & name & "\" ContentType=\"" & ct & "\"/>"
  result.add "</Types>"

proc relsPartName(sourcePart: string): string =
  ## The `_rels` part name for `sourcePart` ("" is the package root).
  if sourcePart.len == 0:
    return packageRelsPart
  let slash = sourcePart.rfind('/')
  if slash < 0:
    return "_rels/" & sourcePart & ".rels"
  sourcePart[0 ..< slash] & "/_rels/" & sourcePart[slash + 1 .. ^1] & ".rels"

proc relativeTarget(sourcePart, resolved: string): string =
  ## Express the resolved part name `resolved` relative to `sourcePart`'s
  ## directory, using `../` for siblings (needed when serializing `.rels`).
  let slash = sourcePart.rfind('/')
  let base = if slash < 0: "" else: sourcePart[0 ..< slash]
  if base.len == 0:
    return resolved
  let sourceDirs = base.split('/')
  let targetDirs = resolved.split('/')
  # Longest common directory prefix.
  var common = 0
  while common < sourceDirs.len and common < targetDirs.len - 1 and
        sourceDirs[common] == targetDirs[common]:
    inc common
  var parts: seq[string]
  for _ in common ..< sourceDirs.len:
    parts.add ".."
  for k in common ..< targetDirs.len:
    parts.add targetDirs[k]
  if parts.len == 0: return resolved
  parts.join("/")

proc serializeRelationships(sourcePart: string,
                            rels: seq[XlsxRelationship]): string =
  ## Rebuild a `.rels` part for `sourcePart`, writing targets relative to it.
  result = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" &
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
  for rel in rels:
    let mode = if rel.mode == tmExternal: " TargetMode=\"External\"" else: ""
    let target =
      if rel.mode == tmExternal: rel.target
      else: relativeTarget(sourcePart, rel.target)
    result.add "<Relationship Id=\"" & rel.id & "\" Type=\"" & rel.kind &
      "\" Target=\"" & target & "\"" & mode & "/>"
  result.add "</Relationships>"

proc nextRelId(rels: openArray[XlsxRelationship]): string =
  ## A fresh `rIdN` not used by `rels`.
  var used: seq[string]
  for rel in rels: used.add rel.id
  var n = 1
  while ("rId" & $n) in used:
    inc n
  "rId" & $n

proc addPart*(pkg: XlsxOpcPackage, name, contentType, content: string): XlsxOpcPart =
  ## Add or replace part `name` with `content`, updating `[Content_Types].xml`.
  ##
  ## The part is written on the next `save`. The content type becomes an
  ## `<Override>` entry. Returns the registered part.
  let normalized = normalizePartName(name, "part name")
  let lowered = asciiLower(normalized)
  pkg.overrides[lowered] = contentType
  pkg.overrideNames[lowered] = normalized
  pkg.markDirty(normalized, content)
  if lowered in pkg.byName:
    let idx = pkg.byName[lowered]
    pkg.parts[idx].contentType = contentType
    pkg.parts[idx].size = content.len
    result = pkg.parts[idx]
  else:
    result = XlsxOpcPart(name: normalized, contentType: contentType,
                       size: content.len)
    pkg.byName[lowered] = pkg.parts.len
    pkg.parts.add result
  pkg.markDirty(contentTypesPart, pkg.serializeContentTypes())

proc hasRelationshipsPart(pkg: XlsxOpcPackage, sourcePart: string): bool =
  ## Whether a `.rels` part exists for `sourcePart`.
  asciiLower(sourcePart) in pkg.rels

proc addRelationship*(pkg: XlsxOpcPackage, sourcePart, kind, target: string,
                      id = ""): string =
  ## Add a relationship to `sourcePart` ("" is the package root) and return the
  ## relationship id. `target` is stored as given (relative to the source part).
  let key = asciiLower(sourcePart)
  var rels = pkg.rels.getOrDefault(key)
  let relId = if id.len > 0: id else: nextRelId(rels)
  # Store the resolved part name; serialization re-relativizes it.
  let resolved = resolveTarget(sourcePart, target)
  rels.add XlsxRelationship(id: relId, kind: kind, target: resolved)
  pkg.rels[key] = rels
  pkg.markDirty(relsPartName(sourcePart),
                serializeRelationships(sourcePart, rels))
  relId

proc setContentType*(pkg: XlsxOpcPackage, name, contentType: string) =
  ## Set the `<Override>` content type of `name` and rewrite `[Content_Types].xml`.
  let normalized = normalizePartName(name, "part name")
  let lowered = asciiLower(normalized)
  pkg.overrides[lowered] = contentType
  pkg.overrideNames[lowered] = normalized
  pkg.markDirty(contentTypesPart, pkg.serializeContentTypes())

proc contentTypeOf*(pkg: XlsxOpcPackage, name: string): string =
  ## Declared content type of `name` (or `application/octet-stream`).
  pkg.contentTypeFor(name)
