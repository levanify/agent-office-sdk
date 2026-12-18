# sheet

Spreadsheets.

- `model/` is the workbook in memory. Rows and columns have permanent keys, so inserting one changes no formula
- `calculator/` reads formulas and works them out. `formulas/` has one file for each Excel function
- `edits/` one file for each edit
- `file/` Excel files and our own saved form
- `layout/` sizes, shown text and drawing instructions
- `read/` what an agent sees
- `editor/` the editor, a separate entry point

A result that we cannot calculate says so. It never looks like a current number.
