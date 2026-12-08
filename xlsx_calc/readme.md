# xlsx_calc

Formula evaluator for the [`xlsx`](../) library, packaged separately.

`xlsx_calc` builds on the read-only formula parser in `xlsx/formula/parser` and adds:

- `xlsx_calc/values` — `XlsxValue` (empty, number, string, boolean, error, array),
  Excel error codes and coercions (`toNumber`, `toText`, `toBool`, `compare`).
- `xlsx_calc/eval` — `evaluate(tree, context)` and `evaluateFormula(text, context)`
  with an arithmetic/logic/text/math function library (`SUM`, `AVERAGE`, `MIN`,
  `MAX`, `COUNT`, `COUNTA`, `ABS`, `SQRT`, `ROUND`, `INT`, `MOD`, `SIGN`, `IF`,
  `AND`, `OR`, `NOT`, `CONCAT`, `LEN`, `UPPER`, `LOWER`, `TRIM`, `NA`,
  `ISERROR`, `ISNUMBER`, `ISTEXT`, `ISBLANK`, `IFERROR`).
- `xlsx_calc/deps` — `formulaReferences`, `DependencyGraph` and
  `topologicalOrder` for recalculation order and cycle detection.

Cell and name lookup is provided by `XlsxCalcContext.resolveCell`,
`resolveRange` and `resolveName`, so the evaluator is independent of the
workbook model.

```nim
import xlsx_calc

doAssert evaluateFormula("1+2*3").number == 7
doAssert evaluateFormula("SUM(1,2,3)").number == 6
doAssert evaluateFormula("IF(2>1,\"yes\",\"no\")").text == "yes"
```

This is **not** a full Excel engine: it implements a core function set and does
not evaluate every built-in function or array-spill semantics. It is out of the
`xlsx` core on purpose; depend on it only when you need to compute results in Nim.

## Tests

From this directory, with the sibling `xlsx` checkout available at `../src`:

```bash
nimble test
```
