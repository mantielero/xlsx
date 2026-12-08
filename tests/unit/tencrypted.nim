import std/[base64, endians, os, strutils, tables]
import nimcrypto/[rijndael, bcmode, hash, hmac, sha2]
import ../../src/xlsx
import ../../src/xlsx/reader/stream
import ../../src/xlsx/book/bookapi
import ../../src/xlsx/zipwriter

const
  cfbSignature = [0xD0'u8, 0xCF'u8, 0x11'u8, 0xE0'u8, 0xA1'u8, 0xB1'u8,
                  0x1A'u8, 0xE1'u8]

proc sha256Bytes(data: openArray[byte]): seq[byte] =
  let d = sha256.digest(data)
  result = newSeq[byte](d.data.len)
  if result.len > 0:
    copyMem(addr result[0], unsafeAddr d.data[0], d.data.len)

proc hmacSha256Bytes(key, data: openArray[byte]): seq[byte] =
  let d = sha256.hmac(key, data)
  result = newSeq[byte](d.data.len)
  if result.len > 0:
    copyMem(addr result[0], unsafeAddr d.data[0], d.data.len)

proc makeIv(salt: seq[byte], blockKey: openArray[byte]): array[16, byte] =
  for i in 0 ..< 16:
    result[i] = 0
  let n = min(salt.len, 16)
  if n > 0:
    copyMem(addr result[0], unsafeAddr salt[0], n)
  for i in 0 ..< min(blockKey.len, 16):
    result[i] = result[i] xor blockKey[i]

proc padToBlock(data: openArray[byte], blockSize = 16): seq[byte] =
  let rem = data.len mod blockSize
  let want = if rem == 0: blockSize else: blockSize - rem
  result = newSeq[byte](data.len + want)
  if data.len > 0:
    copyMem(addr result[0], unsafeAddr data[0], data.len)

proc aesCbcEncrypt(key, iv: openArray[byte], data: openArray[byte]): seq[byte] =
  result = newSeq[byte](data.len)
  case key.len
  of 16:
    var ctx: CBC[aes128]
    ctx.init(key, iv)
    ctx.encrypt(data, result)
    ctx.clear()
  of 32:
    var ctx: CBC[aes256]
    ctx.init(key, iv)
    ctx.encrypt(data, result)
    ctx.clear()
  else:
    raise newException(ValueError, "unsupported key len")

proc passwordUtf16Le(password: string): seq[byte] =
  result = @[]
  for c in password:
    result.add byte(c)
    result.add 0'u8

proc deriveAgileKey(password: string, salt: seq[byte], spinCount: int,
                    blockKey: openArray[byte], keyBits: int): seq[byte] =
  let pw = passwordUtf16Le(password)
  var h = sha256Bytes(salt & pw)
  for i in 0'u32 ..< uint32(spinCount):
    var ib: array[4, byte]
    let ii = i
    littleEndian32(addr ib[0], unsafeAddr ii)
    let iterSeq = @[ib[0], ib[1], ib[2], ib[3]]
    h = sha256Bytes(iterSeq & h)
  let h2 = sha256Bytes(h & @blockKey)
  let needed = keyBits div 8
  if h2.len >= needed:
    result = h2[0 ..< needed]
  else:
    result = newSeq[byte](needed)
    for j in 0 ..< result.len: result[j] = 0x36
    copyMem(addr result[0], unsafeAddr h2[0], h2.len)

proc putU16(buf: var seq[byte], off: int, v: uint16) =
  var b: array[2, byte]
  littleEndian16(addr b[0], unsafeAddr v)
  buf[off] = b[0]; buf[off + 1] = b[1]

proc putU32(buf: var seq[byte], off: int, v: uint32) =
  var b: array[4, byte]
  littleEndian32(addr b[0], unsafeAddr v)
  for i in 0 ..< 4: buf[off + i] = b[i]

proc putU64(buf: var seq[byte], off: int, v: uint64) =
  var b: array[8, byte]
  littleEndian64(addr b[0], unsafeAddr v)
  for i in 0 ..< 8: buf[off + i] = b[i]

proc makeEntry(name: string, objType, color: byte, left, right, child: uint32,
               startSector: uint32, streamSize: uint64): seq[byte] =
  result = newSeq[byte](128)
  # simple ASCII
  var nameLenBytes = 0
  for i, c in name:
    let off = i * 2
    result[off] = byte(c)
    result[off + 1] = 0
    nameLenBytes += 2
  putU16(result, 64, uint16(nameLenBytes + 2)) # includes null
  result[66] = objType
  result[67] = color
  putU32(result, 68, left)
  putU32(result, 72, right)
  putU32(result, 76, child)
  putU32(result, 96, 0) # state
  putU64(result, 100, 0'u64) # created
  putU64(result, 108, 0'u64) # modified
  putU32(result, 116, startSector)
  putU64(result, 120, streamSize)

proc buildCfb(streams: Table[string, seq[byte]]): seq[byte] =
  let sectorSize = 512
  # Fixed order for determinism
  var names: seq[string] = @[]
  for n in ["EncryptionInfo", "EncryptedPackage"]:
    if n in streams: names.add n
  # Layout: header(512) + dir(512) + stream sectors + FAT sectors
  var streamInfo: Table[string, tuple[start: int, size: int, padded: seq[byte]]]
  var nextSector = 1 # dir is sector 0
  for name in names:
    let data = streams.getOrDefault(name)
    let paddedLen = ((data.len + sectorSize - 1) div sectorSize) * sectorSize
    var padded = newSeq[byte](paddedLen)
    if data.len > 0:
      copyMem(addr padded[0], unsafeAddr data[0], data.len)
    streamInfo[name] = (nextSector, data.len, padded)
    nextSector += paddedLen div sectorSize

  # Build FAT entries
  var fat: seq[uint32] = @[]
  fat.add 0xFFFFFFFE'u32 # directory sector 0
  for name in names:
    let info = streamInfo[name]
    let nsec = info.padded.len div sectorSize
    for i in 0 ..< nsec:
      let sec = uint32(info.start + i)
      if i == nsec - 1:
        fat.add 0xFFFFFFFE'u32
      else:
        fat.add sec + 1'u32
  # pad fat to sector boundary
  while fat.len mod (sectorSize div 4) != 0:
    fat.add 0xFFFFFFFF'u32
  var fatSectorsNeeded = fat.len div (sectorSize div 4)
  let fatStart = nextSector
  # add FATSECT entries for FAT sectors themselves
  for i in 0 ..< fatSectorsNeeded:
    fat.add 0xFFFFFFFD'u32
  while fat.len mod (sectorSize div 4) != 0:
    fat.add 0xFFFFFFFF'u32
  fatSectorsNeeded = fat.len div (sectorSize div 4)

  # Header
  result = newSeq[byte](512)
  for i, b in cfbSignature: result[i] = b
  putU16(result, 24, 0x003E'u16) # minor
  putU16(result, 26, 3'u16) # major
  putU16(result, 28, 0xFFFE'u16) # byte order
  putU16(result, 30, 9'u16) # sector shift 512
  putU16(result, 32, 6'u16) # mini sector shift 64
  putU32(result, 44, uint32(fatSectorsNeeded))
  putU32(result, 48, 0'u32) # first dir sector
  putU32(result, 56, 0'u32) # mini stream cutoff - all regular
  putU32(result, 60, 0xFFFFFFFE'u32) # mini fat start
  putU32(result, 64, 0'u32) # mini fat sectors
  putU32(result, 68, 0xFFFFFFFE'u32) # difat start
  putU32(result, 72, 0'u32) # difat sectors
  for i in 0 ..< 109:
    let v = if i < fatSectorsNeeded: uint32(fatStart + i) else: 0xFFFFFFFF'u32
    putU32(result, 76 + i * 4, v)

  # Directory sector: root + stream entries in simple red-black-like order.
  var entries: seq[seq[byte]] = @[]
  # Root child points to first entry index (1-based in dir array = 1)
  let rootChild = if names.len > 0: 1'u32 else: 0xFFFFFFFF'u32
  entries.add makeEntry("Root Entry", 5, 0, 0xFFFFFFFF'u32, 0xFFFFFFFF'u32, rootChild, 0xFFFFFFFE'u32, 0'u64)
  for i, name in names:
    let info = streamInfo[name]
    let left = 0xFFFFFFFF'u32
    let right = if i + 1 < names.len: uint32(i + 2) else: 0xFFFFFFFF'u32
    let color = byte(i mod 2) # 1=black,0=red - simple
    entries.add makeEntry(name, 2, color, left, right, 0xFFFFFFFF'u32, uint32(info.start), uint64(info.size))
  for e in entries: result.add e
  let dirPad = 512 - (entries.len * 128 mod 512)
  if dirPad != 512:
    result.setLen(result.len + dirPad)

  # Stream data
  for name in names:
    let info = streamInfo[name]
    result.add info.padded

  # FAT sectors
  for i in 0 ..< fatSectorsNeeded:
    let base = i * (sectorSize div 4)
    for j in 0 ..< (sectorSize div 4):
      let idx = base + j
      let v = if idx < fat.len: fat[idx] else: 0xFFFFFFFF'u32
      var b: array[4, byte]
      littleEndian32(addr b[0], unsafeAddr v)
      result.add b[0]; result.add b[1]; result.add b[2]; result.add b[3]

proc makeAgileEncrypted(plainZip: string, password: string): seq[byte] =
  var saltKeyData = newSeq[byte](16)
  var saltKeyEnc = newSeq[byte](16)
  for i in 0 ..< 16:
    saltKeyData[i] = byte(1 + i)
    saltKeyEnc[i] = byte(101 + i)
  let spin = 100000
  let keyBits = 256

  var verifierInput = newSeq[byte](16)
  var secretKey = newSeq[byte](32)
  for i in 0 ..< 16: verifierInput[i] = byte(0xA0 + i)
  for i in 0 ..< 32: secretKey[i] = byte(0x10 + i)

  let vk = [0xFE'u8, 0xA7'u8, 0xD2'u8, 0x76'u8, 0x3B'u8, 0x4B'u8, 0x9E'u8, 0x79'u8]
  let vkHash = [0xD7'u8, 0xAA'u8, 0x0F'u8, 0x6D'u8, 0x30'u8, 0x61'u8, 0x34'u8, 0x4E'u8]
  let vkKey = [0x14'u8, 0x6E'u8, 0x0B'u8, 0xE7'u8, 0xAB'u8, 0xAC'u8, 0xD0'u8, 0xD6'u8]

  let k1 = deriveAgileKey(password, saltKeyEnc, spin, vk, keyBits)
  let k2 = deriveAgileKey(password, saltKeyEnc, spin, vkHash, keyBits)
  let k3 = deriveAgileKey(password, saltKeyEnc, spin, vkKey, keyBits)
  let iv1 = makeIv(saltKeyEnc, vk)
  let iv2 = makeIv(saltKeyEnc, vkHash)
  let iv3 = makeIv(saltKeyEnc, vkKey)
  let encVerifierInput = aesCbcEncrypt(k1, iv1, padToBlock(verifierInput))
  let verifierHash = sha256Bytes(verifierInput)
  let encVerifierHash = aesCbcEncrypt(k2, iv2, padToBlock(verifierHash))
  let encKeyValue = aesCbcEncrypt(k3, iv3, padToBlock(secretKey))

  # encrypt package
  let plain = cast[seq[byte]](plainZip)
  let segSize = 4096
  var encryptedData: seq[byte] = @[]
  var segIndex = 0'u32
  var off = 0
  while off < plain.len:
    let chunkLen = min(segSize, plain.len - off)
    var chunk = newSeq[byte](chunkLen)
    copyMem(addr chunk[0], unsafeAddr plain[off], chunkLen)
    let padded = padToBlock(chunk)
    var bk: array[4, byte]
    let si = segIndex
    littleEndian32(addr bk[0], unsafeAddr si)
    let iv = makeIv(saltKeyData, bk)
    encryptedData.add aesCbcEncrypt(secretKey, iv, padded)
    off += chunkLen
    inc segIndex

  let hmacKeyIv = makeIv(saltKeyData, [0x5F'u8,0xB2'u8,0xAD'u8,0x01'u8,0x0C'u8,0xB9'u8,0xE1'u8,0xF6'u8])
  let hmacValIv = makeIv(saltKeyData, [0xA0'u8,0x67'u8,0x7F'u8,0x02'u8,0xB2'u8,0x2C'u8,0x84'u8,0x33'u8])
  var hmacKey = newSeq[byte](32)
  for i in 0 ..< 32: hmacKey[i] = byte(0x55 + i)
  let encHmacKey = aesCbcEncrypt(secretKey, hmacKeyIv, padToBlock(hmacKey))
  let pkgHmac = hmacSha256Bytes(hmacKey, encryptedData)
  let encHmacVal = aesCbcEncrypt(secretKey, hmacValIv, padToBlock(pkgHmac))

  proc b64(b: openArray[byte]): string = base64.encode(b)
  let xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password">
  <keyData saltSize="16" blockSize="16" keyBits="256" hashSize="32" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA256" saltValue="$1"/>
  <dataIntegrity encryptedHmacKey="$2" encryptedHmacValue="$3"/>
  <keyEncryptors>
    <keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">
      <p:encryptedKey spinCount="$4" saltSize="16" blockSize="16" keyBits="256" hashSize="32" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA256" saltValue="$5" encryptedVerifierHashInput="$6" encryptedVerifierHashValue="$7" encryptedKeyValue="$8"/>
    </keyEncryptor>
  </keyEncryptors>
</encryption>""" % [b64(saltKeyData), b64(encHmacKey), b64(encHmacVal), $spin,
                    b64(saltKeyEnc), b64(encVerifierInput), b64(encVerifierHash), b64(encKeyValue)]

  var encInfo: seq[byte] = @[]
  # version 4.4, flags 0x40
  let vMajor = 4'u16; let vMinor = 4'u16; let flags = 0x40'u32
  var h2: array[2, byte]; var h4: array[4, byte]
  littleEndian16(addr h2[0], unsafeAddr vMajor); encInfo.add h2[0]; encInfo.add h2[1]
  littleEndian16(addr h2[0], unsafeAddr vMinor); encInfo.add h2[0]; encInfo.add h2[1]
  littleEndian32(addr h4[0], unsafeAddr flags); for b in h4: encInfo.add b
  for c in xml: encInfo.add byte(c)

  var encPkg: seq[byte] = @[]
  let origSize = uint64(plain.len)
  var h8: array[8, byte]
  littleEndian64(addr h8[0], unsafeAddr origSize)
  for b in h8: encPkg.add b
  encPkg.add encryptedData

  result = buildCfb({"EncryptionInfo": encInfo, "EncryptedPackage": encPkg}.toTable)

proc writeBytesFile(path: string, data: seq[byte]) =
  var s = newString(data.len)
  if data.len > 0:
    copyMem(addr s[0], unsafeAddr data[0], data.len)
  writeFile(path, s)

proc makePlainXlsx(): string =
  let dir = getTempDir() / "xl-enc-test"
  createDir(dir)
  let path = dir / "plain.xlsx"
  let zw = openZipWriter(path)
  zw.addEntry("[Content_Types].xml", """<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>""")
  zw.addEntry("_rels/.rels", """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>""")
  zw.addEntry("xl/workbook.xml", """<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>""")
  zw.addEntry("xl/_rels/workbook.xml.rels", """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>""")
  zw.addEntry("xl/worksheets/sheet1.xml", """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><v>42</v></c><c r="B1" t="str"><v>hello</v></c></row>
  </sheetData>
</worksheet>""")
  zw.close()
  readFile(path)

block:
  let plain = makePlainXlsx()
  let enc = makeAgileEncrypted(plain, "password")
  let dir = getTempDir() / "xl-enc-test"
  createDir(dir)
  let encPath = dir / "encrypted.xlsx"
  writeBytesFile(encPath, enc)

  # Reader stream
  let r = openReader(encPath, XlsxReaderOptions(password: "password"))
  doAssert r.count == 1
  let sheet = r.sheet("Sheet1")
  var rows: seq[seq[string]] = @[]
  for row in sheet.rows:
    var vals: seq[string] = @[]
    for c in row.cells:
      vals.add c.reference & "=" & c.value
    rows.add vals
  r.close()
  doAssert rows.len == 1
  doAssert rows[0] == @["A1=42", "B1=hello"]

  # v2 editor opens an encrypted file with the password.
  let wb = openWorkbook(encPath, password = "password")
  doAssert wb.sheetCount == 1
  doAssert wb["Sheet1"]["A1"].value.asString == "42"
  doAssert wb["Sheet1"]["B1"].value.asString == "hello"
  wb.close()

  # Wrong password
  var wrongPw = false
  try:
    discard openReader(encPath, XlsxReaderOptions(password: "wrong"))
  except XlsxCryptoPasswordError:
    wrongPw = true
  doAssert wrongPw

  # Missing password
  var missingPw = false
  try:
    discard openReader(encPath)
  except XlsxCryptoPasswordError:
    missingPw = true
  doAssert missingPw

  # Non-Agile / Standard versions get a clear diagnosed error.
  block:
    proc makeVersionedCfb(major, minor: uint16): seq[byte] =
      var info: seq[byte] = @[]
      var h2: array[2, byte]
      littleEndian16(addr h2[0], unsafeAddr major); info.add h2[0]; info.add h2[1]
      littleEndian16(addr h2[0], unsafeAddr minor); info.add h2[0]; info.add h2[1]
      var flags = 0'u32
      var h4: array[4, byte]
      littleEndian32(addr h4[0], unsafeAddr flags)
      for b in h4: info.add b
      # minimal body
      info.add byte('<'); info.add byte('/'); info.add byte('>')
      let pkg = @[byte(0),0,0,0,0,0,0,0] # 8-byte size + no data
      buildCfb({"EncryptionInfo": info, "EncryptedPackage": pkg}.toTable)

    for ver in [(3'u16, 2'u16), (4'u16, 2'u16), (2'u16, 2'u16)]:
      let path = dir / "nonagile.xlsx"
      writeBytesFile(path, makeVersionedCfb(ver[0], ver[1]))
      var gotFormatErr = false
      var msg = ""
      try:
        discard openReader(path, XlsxReaderOptions(password: "password"))
      except XlsxCryptoFormatError as e:
        gotFormatErr = true
        msg = e.msg
      doAssert gotFormatErr
      doAssert msg.contains($ver[0] & "." & $ver[1])
      doAssert msg.contains("Agile (4.4)")

  # Malformed encrypted containers fail with typed errors.
  block:
    let path = dir / "bad.xlsx"
    # Not a CFB and not a ZIP - openReader should fail as format error from zip/opc.
    writeFile(path, "not a zip or cfb")
    var bad = false
    try:
      discard openReader(path, XlsxReaderOptions(password: "password"))
    except CatchableError:
      bad = true
    doAssert bad

    # CFB missing required streams.
    let missing = buildCfb({"EncryptionInfo": @[byte(4),0,4,0,0,0,0,0]}.toTable)
    writeBytesFile(path, missing)
    var missingErr = false
    try:
      discard openReader(path, XlsxReaderOptions(password: "password"))
    except XlsxCryptoFormatError:
      missingErr = true
    doAssert missingErr

    # Corrupted data in a minimal way: replace EncryptedPackage bytes by breaking CFB.
    # (Precise payload corruption is test-framework heavy; format-level cases are covered above.)

  removeDir(dir)

echo "tencrypted: ok"
