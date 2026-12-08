## Password hashing for worksheet and workbook protection.
##
## SpreadsheetML protects a sheet or a workbook with a password hash, never with
## encryption. Two families exist and both are implemented here:
##
## - *legacy* — a 16-bit hash stored in the `password` / `workbookPassword`
##   attributes (ECMA-376 §18.2.29; the "legacy XOR" scheme still written by
##   Excel and LibreOffice).
## - *modern* — a salted, iterated digest stored in the `algorithmName`,
##   `hashValue`, `saltValue` and `spinCount` attributes (the same scheme used by
##   package encryption verifiers).
##
## These routines only compute and verify hashes. They do not encrypt parts;
## whole-package encryption lives in `xlsx/offcrypto`.

import std/[base64, strutils]
import nimcrypto/[hash, sha, sha2, sysrand]

type
  ProtectionHash* = object
    ## The modern protection hash fields, as stored in the XML attributes.
    algorithmName*: string
    hashValue*: string
      ## Base64 of the iterated digest.
    saltValue*: string
      ## Base64 of the salt mixed into the first round.
    spinCount*: int
      ## Number of extra hashing iterations.

const
  LegacyHashSeed = 0xCE4B'u16
    ## XOR seed applied to the legacy 16-bit hash.
  LegacyWindowMask = 0x7FFF'u32
    ## Width of the two 15-bit windows the legacy hash folds together.
  MaxSpinCount = 10_000_000
    ## Upper bound accepted for `spinCount`.

# ----------------------------------------------------------------------------
# Legacy 16-bit hash
# ----------------------------------------------------------------------------

proc legacyPasswordHash*(password: string): string =
  ## Compute the legacy protection hash for `password`.
  ##
  ## The password characters are rotated by their 1-based position, split into
  ## two 15-bit windows that are folded together, then mixed with the password
  ## length and a fixed seed. The result is the uppercase 16-bit hex value stored
  ## in the `password`/`workbookPassword` attribute.
  var accumulator = 0'u32
  for i, ch in password:
    let rotated = ch.uint32 shl (i + 1)
    let low = rotated and LegacyWindowMask
    let high = (rotated and (LegacyWindowMask shl 15)) shr 15
    accumulator = accumulator xor (low or high)
  let folded = cast[uint16](accumulator) xor cast[uint16](password.len) xor
    LegacyHashSeed
  result = folded.toHex

proc verifyLegacyPassword*(password, hashHex: string): bool =
  ## Whether `password` matches the legacy `hashHex` (case-insensitive).
  if password.len == 0 or hashHex.len == 0:
    return false
  try:
    legacyPasswordHash(password).toUpperAscii == hashHex.strip.toUpperAscii
  except CatchableError:
    false

# ----------------------------------------------------------------------------
# Modern salted hash
# ----------------------------------------------------------------------------

proc utf16le(s: string): seq[byte] =
  ## Encode `s` as UTF-16LE bytes (no BOM), as password hashing requires.
  ## Code points above U+FFFF become surrogate pairs.
  var i = 0
  while i < s.len:
    let lead = s[i].uint8
    var cp: uint32
    if (lead and 0x80'u8) == 0:
      cp = lead.uint32
      inc i
    elif (lead and 0xE0'u8) == 0xC0'u8 and i + 1 < s.len:
      cp = ((lead and 0x1F'u8).uint32 shl 6) or
           (s[i + 1].uint8 and 0x3F'u8).uint32
      inc i, 2
    elif (lead and 0xF0'u8) == 0xE0'u8 and i + 2 < s.len:
      cp = ((lead and 0x0F'u8).uint32 shl 12) or
           ((s[i + 1].uint8 and 0x3F'u8).uint32 shl 6) or
           (s[i + 2].uint8 and 0x3F'u8).uint32
      inc i, 3
    elif (lead and 0xF8'u8) == 0xF0'u8 and i + 3 < s.len:
      cp = ((lead and 0x07'u8).uint32 shl 18) or
           ((s[i + 1].uint8 and 0x3F'u8).uint32 shl 12) or
           ((s[i + 2].uint8 and 0x3F'u8).uint32 shl 6) or
           (s[i + 3].uint8 and 0x3F'u8).uint32
      inc i, 4
    else:
      cp = 0xFFFD'u32
      inc i
    if cp <= 0xFFFF'u32:
      result.add byte(cp and 0xFF'u32)
      result.add byte((cp shr 8) and 0xFF'u32)
    else:
      let v = cp - 0x10000'u32
      let high = 0xD800'u32 + (v shr 10)
      let low = 0xDC00'u32 + (v and 0x3FF'u32)
      result.add byte(high and 0xFF'u32)
      result.add byte((high shr 8) and 0xFF'u32)
      result.add byte(low and 0xFF'u32)
      result.add byte((low shr 8) and 0xFF'u32)

proc freshSalt(size = 16): seq[byte] =
  ## `size` cryptographically random bytes.
  result = newSeq[byte](size)
  if size > 0 and randomBytes(result[0].addr, size) != size:
    raise newException(IOError, "could not generate a random salt")

proc digest(algorithmName: string, data: openArray[byte]): seq[byte] =
  ## One digest pass with the named hash algorithm.
  template take(d: untyped) =
    let digestValue = d
    result = newSeq[byte](digestValue.data.len)
    copyMem(result[0].addr, unsafeAddr digestValue.data[0], digestValue.data.len)
  case algorithmName.toUpperAscii
  of "SHA-512": take(sha512.digest(data))
  of "SHA-256": take(sha256.digest(data))
  of "SHA-384": take(sha384.digest(data))
  of "SHA-1": take(sha1.digest(data))
  else:
    raise newException(ValueError,
      "unsupported protection hash algorithm: " & algorithmName)

proc iteratedDigest(password, algorithmName: string, salt: openArray[byte],
                    spinCount: int): seq[byte] =
  ## Salt+password digest followed by `spinCount` re-hashes that append the
  ## little-endian iteration index.
  if spinCount < 0 or spinCount > MaxSpinCount:
    raise newException(ValueError, "invalid protection spinCount: " & $spinCount)
  let pw = utf16le(password)
  var buffer = newSeq[byte](salt.len + pw.len)
  for i in 0 ..< salt.len:
    buffer[i] = salt[i]
  for i in 0 ..< pw.len:
    buffer[salt.len + i] = pw[i]
  result = digest(algorithmName, buffer)
  var index: array[4, byte]
  for step in 0 ..< spinCount:
    index[0] = byte(step and 0xFF)
    index[1] = byte((step shr 8) and 0xFF)
    index[2] = byte((step shr 16) and 0xFF)
    index[3] = byte((step shr 24) and 0xFF)
    var round = newSeq[byte](result.len + 4)
    for i in 0 ..< result.len:
      round[i] = result[i]
    for i in 0 ..< 4:
      round[result.len + i] = index[i]
    result = digest(algorithmName, round)

proc makeProtectionHash*(password: string, algorithmName = "SHA-512",
                         spinCount = 100_000,
                         salt: openArray[byte] = []): ProtectionHash =
  ## Compute the modern protection hash for `password`.
  ##
  ## When `salt` is empty a random 16-byte salt is generated. Pass an explicit
  ## salt only to reproduce a known vector.
  let usedSalt = if salt.len > 0: @salt else: freshSalt(16)
  let computed = iteratedDigest(password, algorithmName, usedSalt, spinCount)
  ProtectionHash(
    algorithmName: algorithmName,
    hashValue: encode(computed),
    saltValue: encode(usedSalt),
    spinCount: spinCount)

proc verifyProtectionHash*(password: string, hash: ProtectionHash): bool =
  ## Whether `password` reproduces `hash` (constant-time comparison).
  if password.len == 0 or hash.hashValue.len == 0 or hash.saltValue.len == 0:
    return false
  try:
    let saltBytes = decode(hash.saltValue)
    let expectedBytes = decode(hash.hashValue)
    var salt = newSeq[byte](saltBytes.len)
    if saltBytes.len > 0:
      copyMem(salt[0].addr, saltBytes[0].unsafeAddr, saltBytes.len)
    var expected = newSeq[byte](expectedBytes.len)
    if expectedBytes.len > 0:
      copyMem(expected[0].addr, expectedBytes[0].unsafeAddr, expectedBytes.len)
    let actual = iteratedDigest(password, hash.algorithmName, salt,
                                hash.spinCount)
    if actual.len != expected.len:
      return false
    var diff: byte = 0
    for i in 0 ..< actual.len:
      diff = diff or (actual[i] xor expected[i])
    diff == 0
  except CatchableError:
    false
