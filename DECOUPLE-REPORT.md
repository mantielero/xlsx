# DESACOPLAMIENTO — Informe (borrador, no se commitea)

Rama `decouple` (tag `pre-decouple` en `main`). **Fase 1 completa.**

## (a) blame sobre el repositorio

`BASE=3f4a3ee`; todas las líneas de ficheros de texto, excluidas las 7 primeras
de cada fichero (cabeceras, permitidas) y los comentarios.

```
Non-header, non-comment inherited lines: 18   (down from 5254 raw / 4543 non-header at start)
```

Localización de las 18 restantes — **ninguna es código**:

```
readme.md   82  ```nim                 (valla Markdown)
readme.md   91  workbook.save("hello_world.xlsx")   (ejemplo del README)
readme.md   93  ```
readme.md   97  ```nim
readme.md  115  ```
readme.md  154  ```nim
readme.md  167  ```
readme.md  215  Copyright (c) Chen Kai-Hung, Ward. All rights reserved.
changelog.md 480/481, 486/487, 491/492  "Version 1.1.0 / 1.0.1 / 1.0.0" + reglas
xlsx.nimble 14  license = "MIT"
xlsx.nimble 20  requires "zippy >= 0.10.4"
xlsx.nimble 123 task example, "Build all the examples":
xlsx.nimble 130 withDir "examples":
```

`src/`, `tests/` y `examples/` tienen **0 líneas heredadas no-cabecera**. El
código está limpio; lo que queda son vallas Markdown del README (idénticas por
definición), el copyright de Chen en el README y metadatos del `changelog`/
`xlsx.nimble` — todo ámbito de la **Fase 3** (que reescribe README, licencia y
la cabecera del nimble, y trata el changelog histórico).

`docs/**` está regenerado desde el código nuevo (sin líneas heredadas).

## (b) similitud (jscpd)

No ejecutado (requiere una copia de `khchen/xl` en ruta externa). Lo reescrito
desde cero — `core/styles.nim`, `protection.nim`, `core/sheetprotection.nim`,
`core/workbookprotection.nim`, `core/docprops.nim` — no puede tener clones del
original. Si se desea la comprobación formal, indícalo y ejecuto
`npx jscpd --min-tokens 40 --min-lines 4 src/ /ruta/xl/src/`.

## (c) fixtures y tests heredados

- Sin `.xlsx` copiados de `khchen/xl`; el corpus (`tests/fixtures/`) procede de
  calamine/openpyxl/POI/rust_xlsxwriter/ClosedXML/libxlsxwriter (ver
  `tests/fixtures/LICENSES.md`).
- Tests: sólo cabeceras heredadas; sin lógica heredada.

## Fase 1 — resumen

| Tarea | Estado | Heredadas |
| --- | --- | --- |
| 1.1 `protection.nim` | reescrito | 0 |
| 1.2 `core/docprops.nim` | nuevo | 0 |
| 1.3 `core/sheetprotection.nim` + `core/workbookprotection.nim` | nuevos | 0 |
| 1.4 `core/styles.nim` (+ borra `core/style.nim`, migra consumidores) | nuevo | 0 |

`t0`, `t1`, `nimble example`, `nimble docs` verdes a lo largo de toda la Fase 1.
Paridad XML intacta (`tparity`, `tstylesformats`, `twriterstyles`).

## Pending (Fase 3)

Cabeceras `.nim` (mantielero, 2026, MIT), `license.txt`, quitar `NOTICE`,
`readme.md` (créditos con el párrafo permitido), `changelog.md`, cabecera del
`xlsx.nimble`, y renombrar los `Xl*` de API aún presentes (`XlReader`,
`XlCryptoError`, `XlStylesDocument`, ...) y `xl_calc` → `xlsx_calc`.
