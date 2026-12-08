#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

import std/os

# Package
version       = "2.0.0"
author        = "Jose Maria Garcia"
description   = "xlsx - a pure Nim library to read, write and edit .xlsx/.xlsm/.xltx/.xltm files"
license       = "MIT"
skipDirs      = @["examples", "docs", "xlsx_calc"]
srcDir        = "src"

# Dependencies
requires "nim >= 2.0.16"
requires "zippy >= 0.10.4"
requires "nimcrypto >= 0.6.0"

# Tests
task test, "Run unit and integration tests":
  exec "nim check --mm:orc src/xlsx.nim"
  exec "nim c -r --mm:orc tests/unit/txmlcmp.nim"
  exec "nim c -r --mm:orc tests/unit/txmlio.nim"
  exec "nim c -r --mm:orc tests/unit/tfastfloat.nim"
  exec "nim c -r --mm:orc tests/unit/tzipio.nim"
  exec "nim c -r --mm:orc tests/unit/tencrypted.nim"
  exec "nim c -r --mm:orc tests/unit/tprotection.nim"
  exec "nim c -r --mm:orc tests/unit/tzipdeflate.nim"
  exec "nim c -r --mm:orc --threads:on tests/unit/tzipdeflate.nim"
  exec "nim c -r --mm:orc tests/unit/topc.nim"
  exec "nim c -r --mm:orc tests/unit/tdirty.nim"
  exec "nim c -r --mm:orc tests/unit/tformatregistry.nim"
  exec "nim c -r --mm:orc tests/unit/tnumberformat.nim"
  exec "nim c -r --mm:orc tests/unit/tstreamingwriter.nim"
  exec "nim c -r --mm:orc tests/unit/tschemaorder.nim"
  exec "nim c -r --mm:orc tests/unit/texcellimits.nim"
  exec "nim c -r --mm:orc tests/unit/ttypemap.nim"
  exec "nim c -r --mm:orc tests/unit/tautofit.nim"
  exec "nim c -r --mm:orc tests/unit/tstyles.nim"
  exec "nim c -r --mm:orc tests/unit/tstylesformats.nim"
  exec "nim c -r --mm:orc tests/unit/trichtext.nim"
  exec "nim c -r --mm:orc tests/unit/twriterstyles.nim"
  exec "nim c -r --mm:orc tests/unit/tviews.nim"
  exec "nim c -r --mm:orc tests/unit/tautofilter.nim"
  exec "nim c -r --mm:orc tests/unit/thiddenoutline.nim"
  exec "nim c -r --mm:orc tests/unit/tpagesetup.nim"
  exec "nim c -r --mm:orc tests/unit/tprintareas.nim"
  exec "nim c -r --mm:orc tests/unit/tdataValidations.nim"
  exec "nim c -r --mm:orc tests/unit/tconditionalFormatting.nim"
  exec "nim c -r --mm:orc tests/unit/tdefinednames.nim"
  exec "nim c -r --mm:orc tests/unit/ttables.nim"
  exec "nim c -r --mm:orc tests/unit/tcomments.nim"
  exec "nim c -r --mm:orc tests/unit/timages.nim"
  exec "nim c -r --mm:orc tests/unit/timagedims.nim"
  exec "nim c -r --mm:orc tests/unit/tcharts.nim"
  exec "nim c -r --mm:orc tests/unit/tpreserve.nim"
  exec "nim c -r --mm:orc tests/unit/tdocprops.nim"
  exec "nim c -r --mm:orc tests/unit/tsparklines.nim"
  exec "nim c -r --mm:orc tests/unit/trefs.nim"
  exec "nim c -r --mm:orc tests/unit/trefrewrite.nim"
  exec "nim c -r --mm:orc tests/unit/trefdom.nim"
  exec "nim c -r --mm:orc tests/unit/tfuture.nim"
  exec "nim c -r --mm:orc tests/unit/tfuturewriter.nim"
  exec "nim c -r --mm:orc tests/unit/tarrayformula.nim"
  exec "nim c -r --mm:orc tests/unit/tdynamicarray.nim"
  exec "nim c -r --mm:orc tests/unit/tfullcalc.nim"
  exec "nim c -r --mm:orc tests/unit/tformulaparser.nim"
  exec "nim c -r --mm:orc tests/unit/tbookmodel.nim"
  exec "nim c -r --mm:orc tests/unit/tbooksheetxml.nim"
  exec "nim c -r --mm:orc tests/unit/tbookapi.nim"
  exec "nim c -r --mm:orc tests/unit/tbookapi3b.nim"
  exec "nim c -r --mm:orc tests/unit/tbookobjects.nim"
  exec "nim c -r --mm:orc tests/unit/tbookstyles.nim"
  exec "nim c -r --mm:orc tests/unit/tbookformulas.nim"
  exec "nim c -r --mm:orc tests/unit/tbookstructure.nim"
  exec "nim c -r --mm:orc tests/unit/tbookedit.nim"
  exec "nim c -r --mm:orc tests/unit/tbookvalidation.nim"
  exec "nim c -r --mm:orc tests/unit/tbookcf.nim"
  exec "nim c -r --mm:orc tests/unit/tbooktables.nim"
  exec "nim c -r --mm:orc tests/unit/tbookcomments.nim"
  exec "nim c -r --mm:orc tests/unit/tbookdocprops.nim"
  exec "nim c -r --mm:orc tests/unit/tbookcontainers.nim"
  exec "nim c -r --mm:orc tests/unit/tbookdeferred.nim"
  exec "nim c -r --mm:orc tests/integration/tcli.nim"
  exec "nim c -r --mm:orc tests/integration/tformulacorpus.nim"
  exec "nim c -r --mm:orc tests/integration/tbookidentity.nim"
  exec "nim c -r --mm:orc tests/integration/tdifferential.nim"
  exec "nim c -r --mm:orc tests/integration/tdifferential_stream.nim"
  exec "nim c -r --mm:orc tests/integration/troundtrip.nim"
  exec "nim c -r --mm:orc tests/integration/tstream.nim"
  exec "nim c -r --mm:orc tests/integration/tparity.nim"
  exec "nim c -r --mm:orc tests/integration/tparallel.nim"
  exec "nim c -r --mm:orc --threads:on tests/integration/tparallel.nim"
  exec "nim c -r --mm:orc --threads:off tests/integration/tparallel.nim"
  exec "nim c -r --mm:orc tests/contract/tgolden.nim"
  exec "nim c -r --mm:orc tests/contract/tapi_sketch.nim"
  exec "nim c -r --mm:orc tests/contract/tsrc.nim"
  exec "nim c -r --mm:orc tests/dates/tdates.nim"

task testCompat, "Run OS-compatibility smoke tests (macOS/Windows CI)":
  exec "nim check --mm:orc src/xlsx.nim"
  exec "nim c -r --mm:orc tests/unit/tzipio.nim"
  exec "nim c -r --mm:orc tests/unit/tencrypted.nim"
  exec "nim c -r --mm:orc tests/unit/tprotection.nim"
  exec "nim c -r --mm:orc tests/unit/tzipdeflate.nim"
  exec "nim c -r --mm:orc tests/unit/topc.nim"
  exec "nim c -r --mm:orc tests/unit/tdirty.nim"
  exec "nim c -r --mm:orc tests/unit/tstreamingwriter.nim"
  exec "nim c -r --mm:orc tests/unit/tschemaorder.nim"
  exec "nim c -r --mm:orc tests/integration/tcli.nim"
  exec "nim c -r --mm:orc tests/integration/troundtrip.nim"
  exec "nim c -r --mm:orc tests/integration/tstream.nim"
  exec "nim c -r --mm:orc tests/integration/tparallel.nim"
  exec "nim c -r --mm:orc tests/integration/tparity.nim"
  exec "nim c -r --mm:orc tests/contract/tgolden.nim"
  exec "nim c -r --mm:orc tests/contract/tsrc.nim"

# Examples
task example, "Build all the examples":
  ## Compile and run every example program.
  let names = [
    "cell_referencing", "compat", "demo", "doc_properties", "hello_world",
    "hyperlink", "merge_rich_string", "protection", "skyscrapers", "styles",
    "template", "tutorial1", "tutorial2", "tutorial3"
  ]
  withDir "examples":
    for name in names:
      exec "nim r " & name & ".nim"

# Documentation
task docs, "Generate the HTML API documentation into docs/ (GitHub Pages root)":
  exec "nim doc --project --index:on --path:src --outdir:docs src/xlsx.nim"
  # GitHub Pages entry point and Jekyll opt-out (docgen clears the outdir).
  writeFile("docs/index.html", "<meta http-equiv=\"refresh\" content=\"0; url=xlsx.html\" />\n")
  writeFile("docs/.nojekyll", "")

# Local v2 migration levels (PLAN-V2, section 5.2). CI stays disabled until
# phase 7; these run everything locally.
task t0, "Fast checks: type-check, dependency rules, ratchet":
  exec "nim check --mm:orc src/xlsx.nim"
  exec "bash tools/check-deps.sh"
  exec "bash tools/ratchet.sh"

task t1, "Full unit/integration suite plus dependency rules":
  exec "nim check --mm:orc src/xlsx.nim"
  exec "bash tools/check-deps.sh"
  exec "bash tools/ratchet.sh"
  exec "nim c -r --mm:orc tests/contract/tgolden.nim"
  exec "nim c -r --mm:orc tests/contract/tsrc.nim"
  exec "nim c -r --mm:orc tests/integration/tformulacorpus.nim"
  # `nimble test` runs the complete suite defined above.
  exec "nimble test"

task t2, "t1 plus differentials, up to 5x parallel runs and docs examples":
  exec "nimble t1"
  exec "nim c -r --mm:orc tests/integration/tdifferential.nim"
  exec "nim c -r --mm:orc tests/integration/tdifferential_stream.nim"
  for i in 1 .. 5:
    exec "nim c -r --mm:orc tests/integration/tparallel.nim"

task tsan, "AddressSanitizer and UndefinedBehaviorSanitizer run (Linux)":
  exec "nim c -r --mm:orc -d:useMalloc " &
       "--passC:-fsanitize=address,undefined " &
       "--passL:-fsanitize=address,undefined tests/contract/tgolden.nim"

# Golden capture/verification with the legacy oracle (PLAN-V2, 4.2).
# `nimble golden` verifies. To regenerate a scenario, run its binary with
# `--update` (e.g. `./tests/golden/scenarios_basic --update`).
task golden, "Run golden scenarios against the stored snapshots":
  exec "nim c -r --mm:orc tests/golden/scenarios_basic.nim"
  exec "nim c -r --mm:orc tests/golden/scenarios_edit.nim"

# Sweep (cross-platform)
task sweep, "Delete generated *.xlsx files under examples/":
  for f in listFiles("examples"):
    if f.endsWith(".xlsx"):
      rmFile("examples" / f)
