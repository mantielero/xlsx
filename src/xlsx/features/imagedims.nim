#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Strict image header readers for embedded pictures.
##
## The reader works on bytes and never decodes image data. It recognises PNG,
## JPEG, GIF and BMP headers and reports pixel dimensions in pixels. Unknown
## formats return `xifUnknown` with zero dimensions; a recognised but truncated
## or inconsistent header raises `XlsxImageFormatError`.

type
  XlsxImageError* = object of CatchableError
    ## Base error for image header parsing.
  XlsxImageFormatError* = object of XlsxImageError
    ## A recognised image header is malformed or truncated.
  XlsxImageFormat* = enum
    ## Image formats understood by the header reader.
    xifUnknown
    xifPng
    xifJpeg
    xifGif
    xifBmp
  XlsxImageSize* = object
    ## Pixel dimensions decoded from an image header.
    format*: XlsxImageFormat
      ## Detected format, or `xifUnknown` when the signature is unrecognised.
    width*: int
      ## Pixel width, or zero when it could not be determined.
    height*: int
      ## Pixel height, or zero when it could not be determined.

runnableExamples:
  let png = "\x89PNG\r\n\x1a\n" &
    "\x00\x00\x00\rIHDR" &
    "\x00\x00\x00\x02\x00\x00\x00\x03" &
    "\x08\x06\x00\x00\x00"
  doAssert imageSize(png).format == xifPng
  doAssert imageSize(png).width == 2
  doAssert imageSize(png).height == 3

proc failImage(message: string) {.noreturn.} =
  raise newException(XlsxImageFormatError, message)

proc u16BE(data: openArray[byte], offset: int): int {.inline.} =
  (int(data[offset]) shl 8) or int(data[offset + 1])

proc u32BE(data: openArray[byte], offset: int): int {.inline.} =
  (int(data[offset]) shl 24) or (int(data[offset + 1]) shl 16) or
    (int(data[offset + 2]) shl 8) or int(data[offset + 3])

proc u16LE(data: openArray[byte], offset: int): int {.inline.} =
  int(data[offset]) or (int(data[offset + 1]) shl 8)

proc u32LE(data: openArray[byte], offset: int): int {.inline.} =
  int(data[offset]) or (int(data[offset + 1]) shl 8) or
    (int(data[offset + 2]) shl 16) or (int(data[offset + 3]) shl 24)

proc i32LE(data: openArray[byte], offset: int): int =
  let value = u32LE(data, offset)
  if value >= 0x8000_0000: value - 0x1_0000_0000 else: value

proc pngSize(data: openArray[byte]): XlsxImageSize =
  result.format = xifPng
  if data.len < 24:
    failImage("truncated PNG IHDR")
  if u32BE(data, 8) != 13 or data[12] != ord('I') or data[13] != ord('H') or
     data[14] != ord('D') or data[15] != ord('R'):
    failImage("invalid PNG IHDR")
  result.width = u32BE(data, 16)
  result.height = u32BE(data, 20)
  if result.width <= 0 or result.height <= 0:
    failImage("invalid PNG dimensions")

proc isJpegSof(marker: byte): bool {.inline.} =
  marker in {0xC0'u8 .. 0xC3'u8, 0xC5'u8 .. 0xC7'u8,
             0xC9'u8 .. 0xCB'u8, 0xCD'u8 .. 0xCF'u8}

proc jpegSize(data: openArray[byte]): XlsxImageSize =
  result.format = xifJpeg
  var pos = 2
  while pos < data.len:
    if data[pos] != 0xFF'u8:
      inc pos
      continue
    while pos < data.len and data[pos] == 0xFF'u8:
      inc pos
    if pos >= data.len:
      break
    let marker = data[pos]
    inc pos
    if marker == 0xD9'u8 or marker == 0xDA'u8:
      break
    if marker == 0x01'u8 or marker in {0xD0'u8 .. 0xD7'u8}:
      continue
    if pos + 1 >= data.len:
      failImage("truncated JPEG marker")
    let segmentLength = u16BE(data, pos)
    if segmentLength < 2 or pos + segmentLength > data.len:
      failImage("invalid JPEG segment length")
    if isJpegSof(marker):
      if segmentLength < 7:
        failImage("truncated JPEG SOF marker")
      result.height = u16BE(data, pos + 3)
      result.width = u16BE(data, pos + 5)
      if result.width <= 0 or result.height <= 0:
        failImage("invalid JPEG dimensions")
      return
    pos += segmentLength
  failImage("JPEG SOF marker not found")

proc gifSize(data: openArray[byte]): XlsxImageSize =
  result.format = xifGif
  if data.len < 10:
    failImage("truncated GIF header")
  result.width = u16LE(data, 6)
  result.height = u16LE(data, 8)
  if result.width <= 0 or result.height <= 0:
    failImage("invalid GIF dimensions")

proc bmpSize(data: openArray[byte]): XlsxImageSize =
  result.format = xifBmp
  if data.len < 18:
    failImage("truncated BMP header")
  const dib = 14
  let pixelOffset = u32LE(data, 10)
  if pixelOffset <= dib or pixelOffset > data.len:
    failImage("invalid BMP pixel offset")
  let headerSize = u32LE(data, dib)
  if dib + headerSize > pixelOffset:
    failImage("BMP DIB header overlaps pixel data")
  if headerSize == 12:
    if dib + 8 > data.len:
      failImage("truncated BMP core header")
    result.width = u16LE(data, dib + 4)
    result.height = u16LE(data, dib + 6)
  elif headerSize in [40, 52, 56, 64, 108, 124]:
    if dib + 12 > data.len:
      failImage("truncated BMP info header")
    result.width = i32LE(data, dib + 4)
    result.height = i32LE(data, dib + 8)
    if result.height < 0: result.height = -result.height
  else:
    failImage("unsupported BMP DIB header")
  if result.width <= 0 or result.height <= 0:
    failImage("invalid BMP dimensions")

proc imageSize*(data: openArray[byte]): XlsxImageSize =
  ## Decode dimensions from raw image bytes.
  ##
  ## Unknown signatures produce `xifUnknown` with zero dimensions. Recognised
  ## but malformed headers raise `XlsxImageFormatError`. No image decoding is
  ## performed.
  if data.len >= 8 and data[0] == 0x89'u8 and data[1] == ord('P') and
     data[2] == ord('N') and data[3] == ord('G') and data[4] == 0x0D'u8 and
     data[5] == 0x0A'u8 and data[6] == 0x1A'u8 and data[7] == 0x0A'u8:
    return pngSize(data)
  if data.len >= 2 and data[0] == 0xFF'u8 and data[1] == 0xD8'u8:
    return jpegSize(data)
  if data.len >= 6 and data[0] == ord('G') and data[1] == ord('I') and
     data[2] == ord('F') and data[3] == ord('8') and
     data[4] in {ord('7'), ord('9')} and data[5] == ord('a'):
    return gifSize(data)
  if data.len >= 2 and data[0] == ord('B') and data[1] == ord('M'):
    return bmpSize(data)

proc imageSize*(data: string): XlsxImageSize =
  ## String overload of `imageSize` for bytes read from an OPC part.
  if data.len == 0: return XlsxImageSize()
  let bytes = cast[ptr UncheckedArray[byte]](data[0].addr)
  result = imageSize(bytes.toOpenArray(0, data.len - 1))
