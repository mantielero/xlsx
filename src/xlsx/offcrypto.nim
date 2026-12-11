#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## MS-OFFCRYPTO Agile decryption for encrypted OOXML packages.
##
## An encrypted `.xlsx` is a CFB container with `EncryptionInfo` and
## `EncryptedPackage` streams. This module supports Agile Encryption
## (version 4.4) with password-based key encryption.

import std/[base64, endians, strtabs, strutils, unicode, xmlparser, xmltree]
import nimcrypto/[rijndael, bcmode, hash, hmac, sha, sha2]
import ./cfb

const
  offcryptoMaxPackageSize = 512 * 1024 * 1024'i64

type
  XlsxCryptoError* = object of CatchableError
    ## Base error for encryption/decryption failures.

  XlsxCryptoFormatError* = object of XlsxCryptoError
    ## The encryption metadata is malformed or unsupported.

  XlsxCryptoPasswordError* = object of XlsxCryptoError
    ## The password is missing or incorrect.

  AgileKeyData = object
    saltSize: int
    blockSize: int
    keyBits: int
    hashSize: int
    cipherAlgorithm: string
    cipherChaining: string
    hashAlgorithm: string
    saltValue: seq[byte]

  AgileEncryptedKey = object
    spinCount: int
    saltSize: int
    blockSize: int
    keyBits: int
    hashSize: int
    cipherAlgorithm: string
    cipherChaining: string
    hashAlgorithm: string
    saltValue: seq[byte]
    verifierHashInput: seq[byte]
    verifierHashValue: seq[byte]
    encryptedVerifierHashInput: seq[byte]
    encryptedVerifierHashValue: seq[byte]
    encryptedKeyValue: seq[byte]

  AgileInfo = object
    keyData: AgileKeyData
    integrityHmacKey: seq[byte]
    integrityHmacValue: seq[byte]
    keyEncryptor: AgileEncryptedKey

proc failCrypto(msg: string) {.noreturn.} =
  raise newException(XlsxCryptoFormatError, msg)

proc failPassword(msg: string) {.noreturn.} =
  raise newException(XlsxCryptoPasswordError, msg)

proc failLimit(msg: string) {.noreturn.} =
  raise newException(XlsxCryptoFormatError, msg)

proc u16le(bytes: openArray[byte], off: int): uint16 =
  var v: uint16
  littleEndian16(addr v, unsafeAddr bytes[off])
  v

proc u64le(bytes: openArray[byte], off: int): uint64 =
  var v: uint64
  littleEndian64(addr v, unsafeAddr bytes[off])
  v

proc localName(tag: string): string =
  let colon = tag.find(':')
  if colon >= 0: tag[colon + 1 .. ^1] else: tag

proc findDescendantByLocal(node: XmlNode, name: string): XmlNode =
  if node.kind == xnElement and localName(node.tag) == name:
    return node
  for child in node:
    if child.kind == xnElement:
      let found = findDescendantByLocal(child, name)
      if found != nil: return found
  nil

proc attr(node: XmlNode, name: string): string =
  if node.attrs == nil:
    return ""
  for key, value in pairs(node.attrs):
    if localName(key) == name:
      return value
  ""

proc attrInt(node: XmlNode, name: string, default = 0): int =
  let v = attr(node, name)
  if v.len == 0: return default
  try:
    parseInt(v)
  except ValueError:
    failCrypto("invalid integer attribute " & name & ": " & v)

proc attrBytes(node: XmlNode, name: string): seq[byte] =
  let v = attr(node, name)
  if v.len == 0: return @[]
  try:
    let decoded = decode(v)
    result = newSeq[byte](decoded.len)
    if decoded.len > 0:
      copyMem(addr result[0], unsafeAddr decoded[0], decoded.len)
  except CatchableError:
    failCrypto("invalid base64 attribute " & name)

proc parseAgile(infoXml: string): AgileInfo =
  let root = parseXml(infoXml, {})
  let keyDataNode = findDescendantByLocal(root, "keyData")
  let dataIntegrityNode = findDescendantByLocal(root, "dataIntegrity")
  let encKeyNode = findDescendantByLocal(root, "encryptedKey")
  if keyDataNode == nil or dataIntegrityNode == nil or encKeyNode == nil:
    failCrypto("Agile EncryptionInfo is missing required elements")

  result.keyData = AgileKeyData(
    saltSize: attrInt(keyDataNode, "saltSize"),
    blockSize: attrInt(keyDataNode, "blockSize"),
    keyBits: attrInt(keyDataNode, "keyBits"),
    hashSize: attrInt(keyDataNode, "hashSize"),
    cipherAlgorithm: attr(keyDataNode, "cipherAlgorithm"),
    cipherChaining: attr(keyDataNode, "cipherChaining"),
    hashAlgorithm: attr(keyDataNode, "hashAlgorithm"),
    saltValue: attrBytes(keyDataNode, "saltValue")
  )
  result.integrityHmacKey = attrBytes(dataIntegrityNode, "encryptedHmacKey")
  result.integrityHmacValue = attrBytes(dataIntegrityNode, "encryptedHmacValue")
  result.keyEncryptor = AgileEncryptedKey(
    spinCount: attrInt(encKeyNode, "spinCount"),
    saltSize: attrInt(encKeyNode, "saltSize"),
    blockSize: attrInt(encKeyNode, "blockSize"),
    keyBits: attrInt(encKeyNode, "keyBits"),
    hashSize: attrInt(encKeyNode, "hashSize"),
    cipherAlgorithm: attr(encKeyNode, "cipherAlgorithm"),
    cipherChaining: attr(encKeyNode, "cipherChaining"),
    hashAlgorithm: attr(encKeyNode, "hashAlgorithm"),
    saltValue: attrBytes(encKeyNode, "saltValue"),
    verifierHashInput: attrBytes(encKeyNode, "verifierHashInput"),
    verifierHashValue: attrBytes(encKeyNode, "verifierHashValue"),
    encryptedVerifierHashInput: attrBytes(encKeyNode, "encryptedVerifierHashInput"),
    encryptedVerifierHashValue: attrBytes(encKeyNode, "encryptedVerifierHashValue"),
    encryptedKeyValue: attrBytes(encKeyNode, "encryptedKeyValue")
  )

proc hashData(alg: string, data: openArray[byte]): seq[byte] =
  case alg.toUpperAscii()
  of "SHA1":
    let d = sha1.digest(data)
    result = newSeq[byte](d.data.len)
    copyMem(addr result[0], unsafeAddr d.data[0], d.data.len)
  of "SHA256":
    let d = sha256.digest(data)
    result = newSeq[byte](d.data.len)
    copyMem(addr result[0], unsafeAddr d.data[0], d.data.len)
  of "SHA384":
    let d = sha384.digest(data)
    result = newSeq[byte](d.data.len)
    copyMem(addr result[0], unsafeAddr d.data[0], d.data.len)
  of "SHA512":
    let d = sha512.digest(data)
    result = newSeq[byte](d.data.len)
    copyMem(addr result[0], unsafeAddr d.data[0], d.data.len)
  else:
    failCrypto("unsupported hash algorithm: " & alg)

proc hmacData(alg: string, key, data: openArray[byte]): seq[byte] =
  case alg.toUpperAscii()
  of "SHA1":
    let d = sha1.hmac(key, data)
    result = newSeq[byte](d.data.len)
    copyMem(addr result[0], unsafeAddr d.data[0], d.data.len)
  of "SHA256":
    let d = sha256.hmac(key, data)
    result = newSeq[byte](d.data.len)
    copyMem(addr result[0], unsafeAddr d.data[0], d.data.len)
  of "SHA384":
    let d = sha384.hmac(key, data)
    result = newSeq[byte](d.data.len)
    copyMem(addr result[0], unsafeAddr d.data[0], d.data.len)
  of "SHA512":
    let d = sha512.hmac(key, data)
    result = newSeq[byte](d.data.len)
    copyMem(addr result[0], unsafeAddr d.data[0], d.data.len)
  else:
    failCrypto("unsupported HMAC hash algorithm: " & alg)

proc hashSize(alg: string): int =
  case alg.toUpperAscii()
  of "SHA1": 20
  of "SHA256": 32
  of "SHA384": 48
  of "SHA512": 64
  else: failCrypto("unsupported hash algorithm: " & alg)

proc makeIv(salt: seq[byte], blockKey: openArray[byte], blockSize: int): seq[byte] =
  var buf = newSeq[byte](blockSize)
  if salt.len > 0:
    copyMem(addr buf[0], unsafeAddr salt[0], min(salt.len, blockSize))
  if blockKey.len > 0:
    var i = 0
    while i < blockKey.len and i < blockSize:
      buf[i] = buf[i] xor blockKey[i]
      inc i
  buf

proc aesCbcDecrypt(key, iv, data: openArray[byte]): seq[byte] =
  if data.len == 0: return @[]
  if data.len mod 16 != 0:
    failCrypto("AES-CBC encrypted data length is not a multiple of 16")
  result = newSeq[byte](data.len)
  case key.len
  of 16:
    var ctx: CBC[aes128]
    ctx.init(key, iv)
    ctx.decrypt(data, result)
    ctx.clear()
  of 24:
    var ctx: CBC[aes192]
    ctx.init(key, iv)
    ctx.decrypt(data, result)
    ctx.clear()
  of 32:
    var ctx: CBC[aes256]
    ctx.init(key, iv)
    ctx.decrypt(data, result)
    ctx.clear()
  else:
    failCrypto("unsupported AES key length: " & $key.len)

proc passwordUtf16Le(password: string): seq[byte] =
  # UTF-16LE encoding of password, no BOM.
  result = @[]
  for r in runes(password):
    let v = r.int
    if v <= 0xFFFF:
      result.add byte(v and 0xFF)
      result.add byte((v shr 8) and 0xFF)
    else:
      let u = v - 0x10000
      let high = 0xD800 + (u shr 10)
      let low = 0xDC00 + (u and 0x3FF)
      result.add byte(high and 0xFF)
      result.add byte((high shr 8) and 0xFF)
      result.add byte(low and 0xFF)
      result.add byte((low shr 8) and 0xFF)

proc deriveAgileKey(password: string, salt: seq[byte], hashAlg: string,
                    spinCount: int, blockKey: openArray[byte],
                    keyBits: int): seq[byte] =
  let pw = passwordUtf16Le(password)
  var h = hashData(hashAlg, salt & pw)
  for i in 0'u32 ..< uint32(spinCount):
    var iterBuf: array[4, byte]
    littleEndian32(addr iterBuf[0], unsafeAddr i)
    let iterSeq = @[iterBuf[0], iterBuf[1], iterBuf[2], iterBuf[3]]
    h = hashData(hashAlg, iterSeq & h)
  let h2 = hashData(hashAlg, h & @blockKey)
  let needed = keyBits div 8
  if h2.len >= needed:
    result = h2[0 ..< needed]
  else:
    # pad with 0x36 as per spec
    result = newSeq[byte](needed)
    for i in 0 ..< result.len:
      result[i] = 0x36
    copyMem(addr result[0], unsafeAddr h2[0], h2.len)

proc verifyAgilePassword(info: AgileInfo, password: string): seq[byte] =
  let ke = info.keyEncryptor
  if ke.cipherAlgorithm.toUpperAscii() != "AES" or
     ke.cipherChaining.toUpperAscii() != "CHAININGMODECBC":
    failCrypto("unsupported key encryptor cipher: " & ke.cipherAlgorithm & "/" & ke.cipherChaining)

  let verifierBlockKey = [0xFE'u8, 0xA7'u8, 0xD2'u8, 0x76'u8, 0x3B'u8, 0x4B'u8, 0x9E'u8, 0x79'u8]
  let verifierHashBlockKey = [0xD7'u8, 0xAA'u8, 0x0F'u8, 0x6D'u8, 0x30'u8, 0x61'u8, 0x34'u8, 0x4E'u8]
  let keyValueBlockKey = [0x14'u8, 0x6E'u8, 0x0B'u8, 0xE7'u8, 0xAB'u8, 0xAC'u8, 0xD0'u8, 0xD6'u8]

  let ivVerifier = makeIv(ke.saltValue, verifierBlockKey, ke.blockSize)
  let ivVerifierHash = makeIv(ke.saltValue, verifierHashBlockKey, ke.blockSize)
  let ivKeyValue = makeIv(ke.saltValue, keyValueBlockKey, ke.blockSize)

  let keyVerifier = deriveAgileKey(password, ke.saltValue, ke.hashAlgorithm,
                                    ke.spinCount, verifierBlockKey, ke.keyBits)
  let keyVerifierHash = deriveAgileKey(password, ke.saltValue, ke.hashAlgorithm,
                                       ke.spinCount, verifierHashBlockKey, ke.keyBits)
  let keyKeyValue = deriveAgileKey(password, ke.saltValue, ke.hashAlgorithm,
                                   ke.spinCount, keyValueBlockKey, ke.keyBits)

  let verifierInput = aesCbcDecrypt(keyVerifier, ivVerifier, ke.encryptedVerifierHashInput)
  let verifierHash = aesCbcDecrypt(keyVerifierHash, ivVerifierHash, ke.encryptedVerifierHashValue)
  if verifierInput.len < ke.saltSize:
    failPassword("incorrect password or corrupted verifier")
  let inputHash = hashData(ke.hashAlgorithm, verifierInput[0 ..< ke.saltSize])
  let expectedHash = verifierHash[0 ..< min(verifierHash.len, hashSize(ke.hashAlgorithm))]
  if inputHash.len != expectedHash.len or inputHash != expectedHash:
    failPassword("incorrect password")
  let secretKey = aesCbcDecrypt(keyKeyValue, ivKeyValue, ke.encryptedKeyValue)
  let needed = info.keyData.keyBits div 8
  if secretKey.len < needed:
    failCrypto("decrypted secret key is too short")
  secretKey[0 ..< needed]

proc decryptAgilePackage(info: AgileInfo, secretKey: seq[byte],
                         encryptedPackage: seq[byte]): seq[byte] =
  if encryptedPackage.len < 8:
    failCrypto("EncryptedPackage stream too short")
  let origSize = u64le(encryptedPackage, 0)
  if origSize.int64 > offcryptoMaxPackageSize:
    failLimit("decrypted package exceeds size limit")
  let encryptedData = encryptedPackage[8 .. ^1]
  let kd = info.keyData
  if kd.cipherAlgorithm.toUpperAscii() != "AES" or
     kd.cipherChaining.toUpperAscii() != "CHAININGMODECBC":
    failCrypto("unsupported package cipher: " & kd.cipherAlgorithm & "/" & kd.cipherChaining)

  # Verify data integrity: HMAC key and HMAC value are encrypted with secretKey.
  let hmacKeyIv = makeIv(kd.saltValue, [], kd.blockSize)
  let hmacKeyBlockIv = makeIv(kd.saltValue, [0x5F'u8, 0xB2'u8, 0xAD'u8, 0x01'u8, 0x0C'u8, 0xB9'u8, 0xE1'u8, 0xF6'u8], kd.blockSize)
  let hmacValueBlockIv = makeIv(kd.saltValue, [0xA0'u8, 0x67'u8, 0x7F'u8, 0x02'u8, 0xB2'u8, 0x2C'u8, 0x84'u8, 0x33'u8], kd.blockSize)
  discard hmacKeyIv
  let hmacKey = aesCbcDecrypt(secretKey, hmacKeyBlockIv, info.integrityHmacKey)
  let hmacValue = aesCbcDecrypt(secretKey, hmacValueBlockIv, info.integrityHmacValue)
  let hmacKeyLen = hashSize(kd.hashAlgorithm)
  let hmacKeyTrimmed = hmacKey[0 ..< min(hmacKey.len, hmacKeyLen)]
  let computedHmac = hmacData(kd.hashAlgorithm, hmacKeyTrimmed, encryptedData)
  let expectedHmac = hmacValue[0 ..< min(hmacValue.len, computedHmac.len)]
  if computedHmac != expectedHmac:
    failCrypto("encrypted package HMAC verification failed")

  # Decrypt in 4096-byte segments.
  let segmentSize = 4096
  result = newSeq[byte](encryptedData.len)
  var offset = 0
  var segIndex = 0'u32
  while offset < encryptedData.len:
    let chunkLen = min(segmentSize, encryptedData.len - offset)
    # Pad chunk to block size for AES
    let paddedLen = ((chunkLen + kd.blockSize - 1) div kd.blockSize) * kd.blockSize
    var chunk = newSeq[byte](paddedLen)
    copyMem(addr chunk[0], unsafeAddr encryptedData[offset], chunkLen)
    var blockKeyBuf: array[4, byte]
    littleEndian32(addr blockKeyBuf[0], unsafeAddr segIndex)
    let iv = makeIv(kd.saltValue, blockKeyBuf, kd.blockSize)
    let dec = aesCbcDecrypt(secretKey, iv, chunk)
    copyMem(addr result[offset], unsafeAddr dec[0], chunkLen)
    offset += chunkLen
    inc segIndex
  if result.len.int64 > origSize.int64:
    result.setLen(origSize.int)

proc decryptEncryptedPackage*(path: string, password: string): seq[byte] =
  ## Decrypt an MS-OFFCRYPTO Agile encrypted OOXML package from `path`.
  ## Returns the decrypted ZIP bytes.
  if password.len == 0:
    failPassword("password required for encrypted file")
  let cfb = openCfb(path)
  try:
    if not cfb.hasStream("EncryptionInfo") or not cfb.hasStream("EncryptedPackage"):
      failCrypto("CFB file is not an MS-OFFCRYPTO encrypted OOXML package")
    let infoBytes = cfb.readStream("EncryptionInfo")
    if infoBytes.len < 8:
      failCrypto("EncryptionInfo stream too short")
    let major = u16le(infoBytes, 0)
    let minor = u16le(infoBytes, 2)
    if major != 4 or minor != 4:
      failCrypto("unsupported encryption version " & $major & "." & $minor &
                 "; only Agile (4.4) is supported")
    # bytes 8..end are XML
    var xmlStart = 8
    # Some files have flags at 4-7; XML starts at 8.
    let infoXml = newString(infoBytes.len - xmlStart)
    if infoXml.len > 0:
      copyMem(addr infoXml[0], unsafeAddr infoBytes[xmlStart], infoXml.len)
    let info = parseAgile(infoXml)
    let secretKey = verifyAgilePassword(info, password)
    let encryptedPackage = cfb.readStream("EncryptedPackage")
    result = decryptAgilePackage(info, secretKey, encryptedPackage)
  finally:
    cfb.close()
