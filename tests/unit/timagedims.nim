## Unit tests for Phase 5.6d image dimension helpers.
##
## Header parsing is strict: unknown signatures return zero dimensions, but a
## recognised PNG, JPEG, GIF or BMP header with truncated or inconsistent fields
## raises `XlsxImageFormatError`.

import std/os
import ../../src/xlsx
import ../../src/xlsx/zipio

const ImageFixture = "tests/fixtures/libxlsxwriter/image04.xlsx"

proc repoRoot(): string =
  result = currentSourcePath().splitPath.head / ".." / ".."
  normalizePath(result)

proc expectImageError(body: proc()) =
  try:
    body()
    doAssert false, "expected XlsxImageFormatError"
  except XlsxImageFormatError:
    discard

proc testKnownFormats() =
  let png = "\x89PNG\r\n\x1a\n" &
    "\x00\x00\x00\rIHDR" &
    "\x00\x00\x00\x02\x00\x00\x00\x03" &
    "\x08\x06\x00\x00\x00"
  let pngSize = imageSize(png)
  doAssert pngSize.format == xifPng
  doAssert pngSize.width == 2
  doAssert pngSize.height == 3

  let jpeg = "\xff\xd8\xff\xc0\x00\x10\x08\x00\x03\x00\x02" &
             "\x01\x01\x11\x00\x02\x11\x01\x03\x11\x01"
  let jpegSize = imageSize(jpeg)
  doAssert jpegSize.format == xifJpeg
  doAssert jpegSize.width == 2
  doAssert jpegSize.height == 3

  let gif = "GIF89a\x02\x00\x03\x00"
  let gifSize = imageSize(gif)
  doAssert gifSize.format == xifGif
  doAssert gifSize.width == 2
  doAssert gifSize.height == 3

  var bmp = newString(54)
  bmp[0] = 'B'
  bmp[1] = 'M'
  bmp[10] = char(54)
  bmp[14] = char(40)
  bmp[18] = char(2)
  bmp[22] = char(3)
  let bmpSize = imageSize(bmp)
  doAssert bmpSize.format == xifBmp
  doAssert bmpSize.width == 2
  doAssert bmpSize.height == 3

  var coreBmp = newString(26)
  coreBmp[0] = 'B'
  coreBmp[1] = 'M'
  coreBmp[10] = char(26)
  coreBmp[14] = char(12)
  coreBmp[18] = char(2)
  coreBmp[20] = char(3)
  let coreSize = imageSize(coreBmp)
  doAssert coreSize.format == xifBmp
  doAssert coreSize.width == 2
  doAssert coreSize.height == 3

  var topDownBmp = newString(54)
  topDownBmp[0] = 'B'
  topDownBmp[1] = 'M'
  topDownBmp[10] = char(54)
  topDownBmp[14] = char(40)
  topDownBmp[18] = char(2)
  topDownBmp[22] = char(0xFD)
  topDownBmp[23] = char(0xFF)
  topDownBmp[24] = char(0xFF)
  topDownBmp[25] = char(0xFF)
  let topDownSize = imageSize(topDownBmp)
  doAssert topDownSize.format == xifBmp
  doAssert topDownSize.width == 2
  doAssert topDownSize.height == 3

proc testUnknownAndMalformed() =
  let unknown = imageSize("not an image")
  doAssert unknown.format == xifUnknown
  doAssert unknown.width == 0
  doAssert unknown.height == 0

  expectImageError(proc() = discard imageSize("\x89PNG\r\n\x1a\n"))
  expectImageError(proc() = discard imageSize("\xff\xd8\xff\xc0\x00\x02"))
  expectImageError(proc() = discard imageSize("\xff\xd8\xff\xd9"))
  expectImageError(proc() = discard imageSize("GIF89a"))
  expectImageError(proc() = discard imageSize("BM"))

  var overlappingBmp = newString(54)
  overlappingBmp[0] = 'B'
  overlappingBmp[1] = 'M'
  overlappingBmp[10] = char(26)
  overlappingBmp[14] = char(40)
  overlappingBmp[18] = char(2)
  overlappingBmp[22] = char(3)
  expectImageError(proc() = discard imageSize(overlappingBmp))

  var unsupportedBmp = newString(54)
  unsupportedBmp[0] = 'B'
  unsupportedBmp[1] = 'M'
  unsupportedBmp[10] = char(54)
  unsupportedBmp[14] = char(16)
  expectImageError(proc() = discard imageSize(unsupportedBmp))

proc testLicensedBmp(root: string) =
  let zip = openZip(root / ImageFixture)
  defer: zip.close()
  let size = imageSize(zip.readEntry("xl/media/image1.bmp"))
  doAssert size.format == xifBmp
  doAssert size.width == 32
  doAssert size.height == 32

when isMainModule:
  let root = repoRoot()
  testKnownFormats()
  testUnknownAndMalformed()
  testLicensedBmp(root)
  echo "tests/unit/timagedims.nim: OK"
