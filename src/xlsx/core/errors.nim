#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

## Error hierarchy shared by every part of the library.
##
## `XlsxError` is the common base. The v2 API raises the more specific subtypes so
## callers can distinguish format problems, limit violations, password failures
## and I/O failures.

type
  XlsxError* = object of CatchableError
    ## Base error for the library.

  XlsxFormatError* = object of XlsxError
    ## The input is not valid OOXML or is structurally inconsistent.

  XlsxLimitError* = object of XlsxError
    ## A configured limit (size, depth, entry count, ...) was exceeded.

  XlsxPasswordError* = object of XlsxError
    ## The password is missing, wrong or the encryption is unsupported.

  XlsxIoError* = object of XlsxError
    ## A file could not be read, written or renamed.
