# DESACOPLAMIENTO — Informe (borrador, no se commitea)

Estado tras Fases 1.1, 1.2 y 1.3 (rama `decouple`, tag `pre-decouple` en main).
**La Fase 2 aún NO pasa**: queda la Fase 1.4 (`core/style.nim`), que se ha
dividido (ver `docs/TODO.md`) porque es mucho mayor de lo estimado y su rediseño
es atómico (no admite entregas parciales sin dejar el árbol rojo).

## (a) blame sobre el repositorio

Comando (texto: `.nim/.nims/.nimble/.md/.txt/.sh/.yml/.html/.css`, excluye
`.xlsx` y binarios; `BASE=3f4a3ee`):

```
a) blame: 4.80% (5254/109459)          # todas las líneas
```

Desglose (ficheros de texto, `--line-porcelain`):

- 65592 líneas; 5254 heredadas (8.01%).
- De ellas, **711 son las cabeceras de licencia** (7 líneas/fichero) — permitidas
  por el criterio hasta la Fase 3.
- **4543 líneas heredadas no-cabecera**, concentradas en:
  - `docs/**/*.html`, `docs/nimdoc.out.css` (~4300 líneas): **generado**, se
    regenera con `nimble docs`; no es código fuente.
  - `src/xlsx/core/style.nim`: **85** (el modelo de estilos completo) → Fase 1.4.
  - `src/xlsx/core/docprops.nim`: 9 (campos que quedan con texto heredado).
  - `examples/*.nim`: ~130 líneas en total (comentarios/estructura heredada).
  - `readme.md`: 30, `xlsx.nimble`: 20, `changelog.md`: 8, `license.txt`: 1.

Conclusión (a): **no pasa todavía**. Lo que no es cabecera se reduce a (i) docs
generados —se regenerarán— y (ii) `core/style.nim` (Fase 1.4) más restos menores
en `docprops.nim`, `examples/`, `readme.md`, `xlsx.nimble`, `changelog.md`,
`license.txt` (Fase 3 los elimina al reescribir cabeceras/licencia/README).

## (b) similitud (jscpd)

**No ejecutado todavía**: requiere el repo `xl` original en una ruta externa
(pedido por las reglas: `npx jscpd --min-tokens 40 --min-lines 4 src/ /ruta/xl/src/`).
Por ahora, la reescritura de `protection.nim` (196 líneas propias, 0 heredadas)
y `core/{docprops,sheetprotection,workbookprotection}.nim` son nuevas; `style.nim`
sigue derivado y se reescribirá en 1.4.

## (c) fixtures y tests heredados

- `tests/**` y `examples/**` sólo conservan **cabeceras** heredadas (7 líneas)
  más comentarios de los ejemplos; no hay `doAssert`/lógica heredada salvo
  cabeceras.
- **No** hay `.xlsx` de prueba copiados del repo `xl`: el corpus está en
  `tests/fixtures/` con licencia documentada (`tests/fixtures/LICENSES.md`) y
  procede de calamine/openpyxl/POI/rust_xlsxwriter/ClosedXML/libxlsxwriter, no de
  `khchen/xl`. `git diff 3f4a3ee..HEAD -- '*.xlsx'` sólo muestra binarios
  generados por los ejemplos.

## Qué queda para que (a) pase

1. **Fase 1.4** — reescribir `core/style.nim` (enums, sin `Xl*`, sin `Option`,
   sin `converter`) y adaptar sus ~8 consumidores de `src/`, 8 tests y 5
   ejemplos. Detallado en `docs/TODO.md`.
2. Regenerar `docs/` (`nimble docs`) para eliminar las líneas heredadas de HTML.
3. Fase 3: cabeceras, `license.txt`, `NOTICE`, `readme.md`, `changelog.md`.
