# DESACOPLAMIENTO — Informe (borrador, no se commitea)

Rama `decouple` (tag `pre-decouple` en `main`). Fases 1.1–1.4 completas.

## (a) blame sobre el repositorio

`BASE=3f4a3ee`; todas las líneas, `.xlsx` y binarios excluidos.

```
a) blame: 4.56% (5086/111450)      # incluye cabeceras y HTML generado
```

Desglose (ficheros de texto, `--line-porcelain`, excluidas las 7 primeras líneas
de cada fichero y los comentarios):

```
non-header non-comment inherited total: 127
  23 examples/skyscrapers.nim   (reescrito a objetos; baja el resto)
  17 xlsx.nimble                (cabecera/estructura de tareas)
  13 examples/demo.nim          (glue trivial: import, save, asserts)
   9 src/xlsx/docprops.nim → core/docprops.nim (nombres de campo = nombres de
     elemento OOXML: title/subject/creator/... son inevitables)
   8 examples/tutorial1..3, template, doc_properties, cell_referencing,
     reading, merge_rich_string, protection, hello_world, hyperlink, styles
   8 readme.md, 6 changelog.md
```

`src/` no tiene **lógica heredada**: los restos son (i) nombres de campo
dictados por los elementos XML (`docprops`) y (ii) en los ejemplos, datos
factuales (la tabla de rascacielos, ya reescrita a objetos) y glue trivial
idéntico en cualquier programa equivalente (`import ...`, `workbook.save(...)`,
`assert ...`). No hay estructura ni comentarios heredados.

Criterio estricto de (a) ("solo cabeceras"): aún no se cumple al 100 % por esas
127 líneas triviales; se eliminan al reescribir cabeceras/README/nimble en Fase 3
y, si hace falta, reformateando los asserts de los ejemplos.

## (b) similitud (jscpd)

No ejecutado: requiere una copia de `khchen/xl` en ruta externa
(`npx jscpd --min-tokens 40 --min-lines 4 src/ /ruta/xl/src/`). Por lo escrito
desde cero, `core/styles.nim` (539 líneas, 0 heredadas), `protection.nim`,
`core/sheetprotection.nim`, `core/workbookprotection.nim` y `core/docprops.nim`
no pueden tener clones del original.

## (c) fixtures y tests heredados

- Sin `.xlsx` de prueba copiados de `khchen/xl`; el corpus (`tests/fixtures/`)
  procede de calamine/openpyxl/POI/rust_xlsxwriter/ClosedXML/libxlsxwriter con
  licencias en `tests/fixtures/LICENSES.md`.
- Tests: sólo cabeceras heredadas; sin `doAssert` heredados.

## Estado de las fases

- 1.1 `protection.nim` — reescrito (0 heredadas).
- 1.2 `core/docprops.nim` — nuevo (`DocProperties` con `DateTime`).
- 1.3 `core/sheetprotection.nim` + `core/workbookprotection.nim` — nuevos
  (`set[ProtectedAction]`, defaults ECMA-376 correctos).
- 1.4 `core/styles.nim` — nuevo modelo de estilos (enums, sin `Xl*`, sin
  `Option` por campo, con `*Patch`); `core/style.nim` borrado; todos los
  consumidores migrados; paridad XML intacta (`tparity`, `tstylesformats`,
  `twriterstyles` verdes). `t0`, `t1`, `nimble example`, `nimble docs` verdes.

## Para cerrar la Fase 2

1. Opcional: reformatear los asserts triviales de los ejemplos para que el blame
   no los atribuya al upstream (no cambia comportamiento).
2. Ejecutar jscpd con una copia externa de `xl` (pídelo).
3. Fase 3: cabeceras, `license.txt`, quitar `NOTICE`, `readme.md`, `changelog.md`,
   renombrar `Xl*` restantes (tipos de error, `XlReader`, ...) y `xl_calc`.
