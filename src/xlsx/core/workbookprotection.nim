## Workbook protection model (ECMA-376 §18.2.28, `<workbookProtection>`).
##
## Workbook protection only locks the structure and/or the window layout; the
## hashing of the password reuses the modern scheme in `xlsx/protection`.

type
  WorkbookProtection* = object
    ## The protection state of a workbook.
    lockStructure*: bool
      ## `lockStructure="1"`: prevent adding/removing/reordering sheets.
    lockWindows*: bool
      ## `lockWindows="1"`: freeze the window layout.
    password*: string
      ## Legacy 16-bit hash (hex) in `workbookPassword`, or "".
    algorithmName*, hashValue*, saltValue*: string
      ## Modern hash fields (`workbookAlgorithmName`, ...), or "".
    spinCount*: int
      ## Modern spin count; 0 omits it.

proc isProtected*(p: WorkbookProtection): bool =
  ## Whether any protection flag or password is set.
  p.lockStructure or p.lockWindows or p.password.len > 0 or p.hashValue.len > 0

proc workbookProtectionXml*(p: WorkbookProtection): string =
  ## Serialize `<workbookProtection>`, or "" when unprotected.
  if not p.isProtected:
    return ""
  result = "<workbookProtection"
  if p.lockStructure: result.add " lockStructure=\"1\""
  if p.lockWindows: result.add " lockWindows=\"1\""
  if p.password.len > 0:
    result.add " workbookPassword=\"" & p.password & "\""
  if p.algorithmName.len > 0 and p.hashValue.len > 0:
    result.add " workbookAlgorithmName=\"" & p.algorithmName &
      "\" workbookHashValue=\"" & p.hashValue &
      "\" workbookSaltValue=\"" & p.saltValue &
      "\" workbookSpinCount=\"" & $p.spinCount & "\""
  result.add "/>"
