## Worksheet protection model (ECMA-376 §18.3.1.85, `<sheetProtection>`).
##
## A protected sheet exposes a set of *allowed* editing actions. The XML stores
## the inverse: an attribute present with `1` locks the action, and an attribute
## absent means the action is **locked** for the editing actions (`formatCells`,
## `insertRows`, ...) but **allowed** for `selectLockedCells` /
## `selectUnlockedCells`. This asymmetry is handled here so callers only deal
## with `allowed: set[ProtectedAction]`.

type
  ProtectedAction* = enum
    ## An editing action that sheet protection can allow.
    paSelectLockedCells
    paSelectUnlockedCells
    paFormatCells
    paFormatColumns
    paFormatRows
    paInsertColumns
    paInsertRows
    paInsertHyperlinks
    paDeleteColumns
    paDeleteRows
    paSort
    paAutoFilter
    paPivotTables

  SheetProtection* = object
    ## The protection state of a worksheet.
    enabled*: bool
      ## Whether the sheet is protected at all (`sheet="1"`).
    objects*: bool
      ## Whether drawing objects are locked (`objects="1"`).
    scenarios*: bool
      ## Whether scenarios are locked (`scenarios="1"`).
    allowed*: set[ProtectedAction]
      ## Actions the user may still perform while protected.
    password*: string
      ## Legacy 16-bit hash (hex), or "" for none.
    algorithmName*, hashValue*, saltValue*: string
      ## Modern hash fields, or "" for none.
    spinCount*: int
      ## Modern spin count; 0 omits it.

const
  XmlTrueAttribute* = "1"

proc defaultAllowed*(): set[ProtectedAction] =
  ## The actions allowed when protection is enabled but no permission attribute
  ## is present. Only the two selection actions are allowed by default.
  {paSelectLockedCells, paSelectUnlockedCells}

proc ooxmlAttribute*(action: ProtectedAction): string =
  ## The `<sheetProtection>` attribute name for `action`.
  case action
  of paSelectLockedCells: "selectLockedCells"
  of paSelectUnlockedCells: "selectUnlockedCells"
  of paFormatCells: "formatCells"
  of paFormatColumns: "formatColumns"
  of paFormatRows: "formatRows"
  of paInsertColumns: "insertColumns"
  of paInsertRows: "insertRows"
  of paInsertHyperlinks: "insertHyperlinks"
  of paDeleteColumns: "deleteColumns"
  of paDeleteRows: "deleteRows"
  of paSort: "sort"
  of paAutoFilter: "autoFilter"
  of paPivotTables: "pivotTables"

proc fromOoxmlAttribute*(name: string): (bool, ProtectedAction) =
  ## Map a `<sheetProtection>` attribute name to its action. The `bool` is
  ## `false` when `name` is not an action attribute.
  for action in ProtectedAction:
    if ooxmlAttribute(action) == name:
      return (true, action)
  (false, paSelectLockedCells)

proc protectsByDefault*(action: ProtectedAction): bool =
  ## Whether the action is *blocked* when its attribute is absent.
  ##
  ## ECMA-376 makes the selection actions allowed by default and the editing
  ## actions locked by default; this is the asymmetry the raw XML exposes.
  action notin {paSelectLockedCells, paSelectUnlockedCells}

proc allowedFromAttributes*(present: set[ProtectedAction]): set[ProtectedAction] =
  ## Build the allowed set from the actions whose XML attribute was present
  ## (their value decoded separately). Callers that only know presence use this
  ## for the default-inverse semantics; see `applyAttribute`.
  result = {}
  for action in ProtectedAction:
    if action in present:
      result.incl action

proc applyAttribute*(allowed: var set[ProtectedAction], action: ProtectedAction,
                     lockedValue: bool) =
  ## Fold one `<sheetProtection>` attribute into the allowed set.
  ##
  ## `lockedValue` is the decoded `1`/`0` value: `1` locks, `0` allows. The
  ## editing actions default to locked (so only an explicit `0` allows them),
  ## while the selection actions default to allowed (so only an explicit `1`
  ## locks them).
  let permits = not lockedValue
  if permits:
    allowed.incl action
  else:
    allowed.excl action

proc isAllowed*(p: SheetProtection, action: ProtectedAction): bool =
  ## Whether `action` is permitted under this protection.
  not p.enabled or action in p.allowed

proc allows*(p: SheetProtection, action: ProtectedAction): bool =
  ## Alias of `isAllowed`.
  p.isAllowed(action)

proc sheetProtectionXml*(p: SheetProtection): string =
  ## Serialize the `<sheetProtection>` element, or "" when unprotected.
  ##
  ## Allowed editing actions are written as `="0"` (the raw attribute locks the
  ## action); locked selection actions become an explicit `="1"`.
  if not p.enabled and p.password.len == 0 and p.hashValue.len == 0:
    return ""
  result = "<sheetProtection sheet=\"1\""
  if p.objects: result.add " objects=\"1\""
  if p.scenarios: result.add " scenarios=\"1\""
  for action in ProtectedAction:
    let allowed = action in p.allowed
    if action notin {paSelectLockedCells, paSelectUnlockedCells} and allowed:
      result.add ' ' & ooxmlAttribute(action) & "=\"0\""
    elif action in {paSelectLockedCells, paSelectUnlockedCells} and not allowed:
      result.add ' ' & ooxmlAttribute(action) & "=\"1\""
  if p.password.len > 0:
    result.add " password=\"" & p.password & "\""
  if p.algorithmName.len > 0 and p.hashValue.len > 0:
    result.add " algorithmName=\"" & p.algorithmName & "\" hashValue=\"" &
      p.hashValue & "\" saltValue=\"" & p.saltValue & "\" spinCount=\"" &
      $p.spinCount & "\""
  result.add "/>"
