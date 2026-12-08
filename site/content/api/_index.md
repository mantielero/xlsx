---
title: "API Reference"
description: "Full API reference generated from the embedded documentation in the xlsx source code."
---

The reference below is generated with `nim doc` from the source (`src/`). It documents every public type, proc, iterator and constant exposed by the library.

<div class="api-note">
<p><strong>Tip:</strong> Start with <a href="../xlsx/book/bookapi.html"><code>xlsx/book/bookapi</code></a> for the ergonomic editor API, or <a href="../xlsx.html"><code>xlsx</code></a> for the top-level re-export that brings the whole public surface into scope.</p>
</div>

## Main modules

<ul class="module-list">
  <li><span class="module-name"><a href="../xlsx.html">xlsx</a></span><span class="module-desc">Top-level entry point; re-exports the full public API.</span></li>
  <li><span class="module-name"><a href="../xlsx/book/bookapi.html">xlsx/book/bookapi</a></span><span class="module-desc">Ergonomic 1-based editor: <code>Workbook</code>, <code>Sheet</code>, <code>Cell</code>, <code>Range</code>, styles, formulas, structural edits, features.</span></li>
  <li><span class="module-name"><a href="../xlsx/reader.html">xlsx/reader</a></span><span class="module-desc">Streaming reader for bounded-memory row iteration.</span></li>
  <li><span class="module-name"><a href="../xlsx/writer.html">xlsx/writer</a></span><span class="module-desc">Constant-memory streaming writer.</span></li>
  <li><span class="module-name"><a href="../xlsx/typemap.html">xlsx/typemap</a></span><span class="module-desc">Typed <code>toSheet</code> / <code>fromSheet</code> mapping for objects and tuples.</span></li>
  <li><span class="module-name"><a href="../xlsx/styles.html">xlsx/styles</a></span><span class="module-desc">Style-document access for existing workbooks (cellXfs, named styles, dxfs, theme/indexed colors).</span></li>
  <li><span class="module-name"><a href="../xlsx/richtext.html">xlsx/richtext</a></span><span class="module-desc">Rich-text runs (inline/shared strings).</span></li>
  <li><span class="module-name"><a href="../xlsx/protection.html">xlsx/protection</a></span><span class="module-desc">Legacy XOR and modern SHA hash helpers for sheet/workbook protection.</span></li>
</ul>

## Formula tooling

<ul class="module-list">
  <li><span class="module-name"><a href="../xlsx/formula/parser.html">xlsx/formula/parser</a></span><span class="module-desc">Tokenizer and AST parser for A1/R1C1/3D/structured references.</span></li>
  <li><span class="module-name"><a href="../xlsx/formula/refs.html">xlsx/formula/refs</a></span><span class="module-desc">A1 reference rewriting for structural edits.</span></li>
  <li><span class="module-name"><a href="../xlsx/formula/future.html">xlsx/formula/future</a></span><span class="module-desc">Qualification of Excel 2010+ / dynamic-array / lambda function names (<code>_xlfn.</code>, <code>_xlws.</code>, <code>_xlpm.</code>).</span></li>
</ul>

## Core and infrastructure

<ul class="module-list">
  <li><span class="module-name"><a href="../xlsx/core/value.html">xlsx/core/value</a></span><span class="module-desc">The <code>Value</code> type and its accessors/conversions.</span></li>
  <li><span class="module-name"><a href="../xlsx/core/styles.html">xlsx/core/styles</a></span><span class="module-desc">Immutable style values: font, fill, border, alignment, number format, color.</span></li>
  <li><span class="module-name"><a href="../xlsx/core/refs.html">xlsx/core/refs</a></span><span class="module-desc">Cell/range reference helpers.</span></li>
  <li><span class="module-name"><a href="../xlsx/core/errors.html">xlsx/core/errors</a></span><span class="module-desc">Error types: <code>XlsxError</code>, <code>XlsxFormatError</code>, <code>XlsxLimitError</code>, <code>XlsxPasswordError</code>, <code>XlsxIoError</code>.</span></li>
  <li><span class="module-name"><a href="../xlsx/zipio.html">xlsx/zipio</a></span><span class="module-desc">ZIP reading (stored/deflate, ZIP64, bounded reads).</span></li>
  <li><span class="module-name"><a href="../xlsx/opc.html">xlsx/opc</a></span><span class="module-desc">OPC parts, content types and relationships.</span></li>
  <li><span class="module-name"><a href="../xlsx/offcrypto.html">xlsx/offcrypto</a></span><span class="module-desc">MS-OFFCRYPTO Agile encrypted workbook reading.</span></li>
  <li><span class="module-name"><a href="../xlsx/util/autofit.html">xlsx/util/autofit</a></span><span class="module-desc">Font-free column width and row height estimation.</span></li>
  <li><span class="module-name"><a href="../theindex.html">Symbol index</a></span><span class="module-desc">Alphabetical index of every documented symbol.</span></li>
</ul>

## More

- [Compatibility matrix (COMPAT.md)](https://github.com/mantielero/xlsx/blob/main/docs/COMPAT.md) — read/write/preserve status per feature.
- [Migration guide (MIGRATING.md)](https://github.com/mantielero/xlsx/blob/main/docs/MIGRATING.md) — moving from the v1 API to 2.0.0.
- [Changelog](https://github.com/mantielero/xlsx/blob/main/changelog.md).
