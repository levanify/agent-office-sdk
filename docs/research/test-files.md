# What the test spreadsheets use

Counted 18 December 2026 from the 14 Excel files in `test-files/`. Only structure was counted. No figures or text from the models are repeated here.

## Summary

Twelve files are unique, because two are exact copies. They cover four companies, all saved by Excel. Together they hold about 1.05 million formulas, and Excel saved a result for every one.

| | Smallest model | Largest model |
| --- | --- | --- |
| Formulas | 15,920 | 134,381 |
| Cells | 44,229 | 275,464 |
| Sheets | 5 | 27, of which up to 18 are hidden |
| Named ranges | 174 | 15,695, of which up to 5,625 are broken |

## Functions

Cell formulas use **29 built-in functions**. Univer and BetterOffice both cover all of them.

`SUM`, `IF`, `ISERROR`, `AVERAGE`, `MONTH`, `YEAR`, `OFFSET`, `MATCH`, `VLOOKUP`, `CONCATENATE`, `AVERAGEIFS`, `RIGHT`, `INDEX`, `MAX`, `SUMIF`, `SUMPRODUCT`, `SUMIFS`, `LEFT`, `RATE`, `ISNUMBER`, `AVERAGEIF`, `IFERROR`, `ROUND`, `ABS`, `TODAY`, `TRANSPOSE`, `CELL`, `MROUND`, `ROUNDDOWN`

Conditional formats and named ranges use **six more**: `COLUMN`, `COUNT`, `COUNTA`, `EXACT`, `NOT` and `ROW`. That makes 35. An earlier version of this page missed these six.

No formula puts one `IF` inside another. The deepest nesting of any functions is four levels.

The files also use **4 data add-in functions**, from FactSet, Visible Alpha, Thomson Reuters and an exchange feed, in 1,834 formulas. None are from Bloomberg or Capital IQ. These only work with a paid data service, so we cannot recalculate them.

## Features

| Feature | Files, of 14 | Most in one file |
| --- | --- | --- |
| Grouped and hidden rows and columns | 14 | 359 grouped rows |
| Formulas across sheets | 14 | 47,235 |
| Frozen panes | 14 | 11 sheets |
| Error values saved in cells | 13 | More than 20,000 |
| Charts: bar and line only | 9 | 6 |
| Dropdowns and input rules | 9 | 10 |
| Comments | 8 | 1,481 |
| Conditional formatting | 7 | 20 rules |
| Protected sheets | 6 | 1 |
| Circular calculation turned on | 3 | |
| Links to other workbooks | 1 | 4 |
| Sensitivity tables, pivot tables, macros, sparklines, newer chart types | 0 | |

## What this means

- **Size matters more than variety.** A small set of functions has to run quickly over 134,000 formulas.
- **Errors are normal.** The largest models hold about 19,000 `#REF!` results. We must reproduce them, not hide them.
- **`OFFSET` needs care.** It works out which cells to read while calculating, so tracing must use the cells it actually read. One model has 7,132 of these formulas.
- **Versions of the same model are useful.** There are six of one company and three of another, so they can test "what changed between these two versions".

## Not covered yet

A model with a sensitivity table, one with Bloomberg or Capital IQ formulas, one with nested `IF`s, any decks, and any Word reports.
