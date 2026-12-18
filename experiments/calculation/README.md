# Calculation test

A throwaway calculator that checks one question: can we match Excel on the test models? It is evidence for the plan, not the start of the product. It reads an Excel file, calculates every formula from the typed-in cells, and compares each result with the one Excel saved.

It uses no libraries and needs Node 22 or later.

```bash
node experiments/calculation/run.mjs
```

```bash
node experiments/calculation/nested.mjs
```

```bash
node experiments/calculation/ripple.mjs
```

```bash
node experiments/calculation/univer-has.mjs
```

The first command takes about 50 seconds on an Apple M4 and needs the Excel files in `test-files/`, which are not in version control. It runs every model twice, with 4 MB and with 1 MB for nested calls. It fails if any result differs in either, if a sheet that is nine rows and five columns larger gives another result, if breaking a function goes unnoticed, or if a wrong saved answer changes a cell that should not depend on it.

| File | Does |
| --- | --- |
| `load.mjs` | Reads the Excel file |
| `parse.mjs` | Turns a formula's text into a tree |
| `calc.mjs` | Calculates |
| `run.mjs` | Compares with Excel, then breaks things on purpose to prove the comparison works |
| `nested.mjs` | Checks what the models do not contain, such as nested `IF`s and arrays of different sizes, against answers worked out by hand: 56 checks. It also covers a formula that was saved without an answer |
| `ripple.mjs` | Changes 400 typed numbers, one at a time, and measures the whole recorded change with its undo. It first checks that nothing moves without an edit |
| `univer-has.mjs` | Checks that Univer's code, in `reference/`, has each of our 235 functions |
| `results.json` | The last run. Counts only, with nothing from the models |

What it found is in [docs/research/calculation-test.md](../../docs/research/calculation-test.md).
