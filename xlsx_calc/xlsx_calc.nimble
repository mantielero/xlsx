#====================================================================
#
#         xlsx - Open XML Spreadsheet Library for Nim
#               Copyright (c) 2026 Nim Community
#
#====================================================================

# Package
version       = "0.1.0"
author        = "Nim Community"
description   = "Formula evaluator for the xlsx library (separate package)"
license       = "MIT"
srcDir        = "src"
skipDirs      = @["tests"]

# Dependencies
requires "nim >= 2.0.16"
# The sibling `xlsx` package is resolved by path (`--path:../src`), not from the
# Nimble registry (whose `xlsx` entry is an unrelated project). Uncomment the
# requirement below when publishing this sub-package under its own name:
# requires "xlsx >= 2.0.0"

# `xlsx` resolves from the installed Nimble package; `--path:../src` additionally
# resolves it from the sibling checkout when running inside the repository.
# `--path:src` exposes this package's own modules.
task test, "Run xlsx_calc unit tests":
  exec "nim c -r --mm:orc --path:../src --path:src tests/tvalues.nim"
  exec "nim c -r --mm:orc --path:../src --path:src tests/teval.nim"
  exec "nim c -r --mm:orc --path:../src --path:src tests/tdeps.nim"
