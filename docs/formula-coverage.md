# Which formulas we calculate

The first version calculates **235 functions**. Any other function keeps the result Excel saved, so it never breaks a file.

## Three groups

| Group | Functions | Treatment |
| --- | --- | --- |
| **1. In your models** | 35 | Calculated. Every result must match Excel |
| **2. Common in finance work** | 200 | Calculated. Each is tested against answers made by Excel |
| **3. Everything else** | The rest of Excel, plus all data add-ins | Keeps Excel's saved result. The cell is marked, and so is every cell that uses it. If one of its inputs changes, the mark becomes "out of date" |

**Groups 1 and 2 are a promise.** The first version does not ship until all 235 pass. Only you can take one off the list.

If someone types a function from group 3 into a new cell, there is no saved result to keep. The edit is refused with the reason `unsupported`, and the message names the function. We never show a number we cannot stand behind without marking it.

## Group 1: in your models

Cell formulas use 29 functions:

`ABS` `AVERAGE` `AVERAGEIF` `AVERAGEIFS` `CELL` `CONCATENATE` `IF` `IFERROR` `INDEX` `ISERROR` `ISNUMBER` `LEFT` `MATCH` `MAX` `MONTH` `MROUND` `OFFSET` `RATE` `RIGHT` `ROUND` `ROUNDDOWN` `SUM` `SUMIF` `SUMIFS` `SUMPRODUCT` `TODAY` `TRANSPOSE` `VLOOKUP` `YEAR`

Conditional formats and named ranges use six more:

`COLUMN` `COUNT` `COUNTA` `EXACT` `NOT` `ROW`

Our throwaway calculator already agrees with Excel, to at least 10 digits, wherever the models use 28 of the first 29. `CELL` returns a file path, so its result is copied. Other ways of using the same functions, such as finding the nearest value with `MATCH`, are not tested yet. The details are in [research/calculation-test.md](research/calculation-test.md).

## Group 2: common in finance work

| Area | Functions |
| --- | --- |
| Logic (12) | `AND` `OR` `XOR` `IFS` `SWITCH` `IFNA` `TRUE` `FALSE` `LET` `LAMBDA` `MAP` `REDUCE` |
| Lookup and arrays (27) | `CHOOSE` `HLOOKUP` `LOOKUP` `XLOOKUP` `XMATCH` `INDIRECT` `ADDRESS` `ROWS` `COLUMNS` `HYPERLINK` `FILTER` `SORT` `SORTBY` `UNIQUE` `SEQUENCE` `VSTACK` `HSTACK` `TAKE` `DROP` `TOCOL` `TOROW` `BYROW` `BYCOL` `MMULT` `MINVERSE` `SUBTOTAL` `AGGREGATE` |
| Finance (34) | `NPV` `XNPV` `IRR` `XIRR` `MIRR` `PV` `FV` `PMT` `IPMT` `PPMT` `NPER` `CUMIPMT` `CUMPRINC` `EFFECT` `NOMINAL` `RRI` `SLN` `DB` `DDB` `SYD` `VDB` `PRICE` `YIELD` `DURATION` `MDURATION` `ACCRINT` `DISC` `COUPNUM` `COUPPCD` `COUPNCD` `COUPDAYS` `COUPDAYBS` `TBILLPRICE` `TBILLYIELD` |
| Dates (21) | `DATE` `DATEVALUE` `DAY` `DAYS` `DAYS360` `EDATE` `EOMONTH` `HOUR` `MINUTE` `SECOND` `TIME` `NOW` `NETWORKDAYS` `NETWORKDAYS.INTL` `WORKDAY` `WORKDAY.INTL` `WEEKDAY` `WEEKNUM` `ISOWEEKNUM` `YEARFRAC` `DATEDIF` |
| Statistics (46) | `MIN` `MAXA` `MINA` `COUNTBLANK` `COUNTIF` `COUNTIFS` `MAXIFS` `MINIFS` `AVERAGEA` `MEDIAN` `MODE` `LARGE` `SMALL` `RANK` `RANK.EQ` `PERCENTILE` `PERCENTILE.INC` `PERCENTRANK` `QUARTILE` `QUARTILE.INC` `STDEV` `STDEV.S` `STDEV.P` `STDEVP` `VAR` `VAR.S` `VAR.P` `VARP` `COVARIANCE.S` `COVARIANCE.P` `CORREL` `SLOPE` `INTERCEPT` `RSQ` `FORECAST` `FORECAST.LINEAR` `TREND` `GROWTH` `LINEST` `GEOMEAN` `HARMEAN` `NORMSDIST` `NORM.S.DIST` `NORM.DIST` `NORM.S.INV` `NORM.INV` |
| Maths (21) | `PRODUCT` `SUMSQ` `ROUNDUP` `CEILING` `CEILING.MATH` `FLOOR` `FLOOR.MATH` `INT` `TRUNC` `MOD` `QUOTIENT` `SIGN` `SQRT` `POWER` `EXP` `LN` `LOG` `LOG10` `PI` `RAND` `RANDBETWEEN` |
| Text (24) | `TEXT` `VALUE` `CONCAT` `TEXTJOIN` `LEN` `MID` `FIND` `SEARCH` `SUBSTITUTE` `REPLACE` `TRIM` `CLEAN` `UPPER` `LOWER` `PROPER` `REPT` `CHAR` `CODE` `FIXED` `DOLLAR` `NUMBERVALUE` `TEXTBEFORE` `TEXTAFTER` `TEXTSPLIT` |
| Checks on a value (15) | `ISBLANK` `ISERR` `ISNA` `ISTEXT` `ISNONTEXT` `ISLOGICAL` `ISREF` `ISEVEN` `ISODD` `ISFORMULA` `NA` `N` `T` `TYPE` `ERROR.TYPE` |

This list is my judgement of what finance models use. It is not measured, so it should grow when you send more files. Univer's open code has all 235, so each has a second reference. `node experiments/calculation/univer-has.mjs` checks that.

**Twenty-three of them need more than a file of their own.** `LET`, `LAMBDA`, `MAP`, `REDUCE`, `BYROW` and `BYCOL` use names that live only inside one formula. `FILTER`, `SORT`, `UNIQUE`, `LINEST` and 13 others can give back a block of cells that spills over its neighbours. Both are abilities of the calculator. [Unit 1.11](build-units.md#111-the-other-200-functions) builds and tests them first.

## Group 3: everything else

Excel has about 500 functions, and we will not calculate all of them in the first version. `CHOOSECOLS` is one we leave out. Unit 0.2 makes the full list from Microsoft's documentation, with one of three marks for each: calculated, kept, or planned. Known limits stand beside each function, such as "`CELL` gives the title of the file and never a path". It stays in the repository, so a customer can look up any function, and a script compares it with the code.

After the first version we move functions up from this group in the order customers need them. Each release after that adds at least one group of them, until every function that needs no outside data is calculated.

## Bloomberg, Capital IQ, FactSet and similar

These functions fetch data from a paid service through software installed next to Excel. We cannot run them, and neither can any other engine.

1. The cell keeps the last result Excel saved.
2. Formulas that use it calculate normally from that result.
3. Both are marked "based on saved data", with the date the file was last calculated.
4. When someone refreshes the file in Excel and uploads it, the new results replace the old ones, and the history shows what moved.

Your models have 1,834 of these formulas, from FactSet, Visible Alpha, Thomson Reuters and an exchange feed. They contain no Bloomberg or Capital IQ formulas, so we still need a file with some to test. Any function we do not recognise gets the same treatment, so this does not depend on a list of vendors.

Formulas of Bloomberg, S&P Capital IQ, FactSet and LSEG are recognised by name, so replies, the editor and downloads say whose value a cell holds. `fetch` with `what: "addIns"` lists them with their inputs. `confirmResults` with `values` takes new values that somebody copied from Excel, and keeps the formulas. No sample file from a licensed terminal has been tried yet: our tests use files that we wrote with the documented names of the functions.

A direct connection to a data provider could come later, for customers who hold a licence that allows it.

## How we prove each function

Excel is the judge, and it is installed on this Mac. A few functions have no fixed answer, so they are checked another way:

| Kind | Functions | How we check |
| --- | --- | --- |
| Fixed result | 230 | Must match Excel's answer |
| Depends on the date or time | `TODAY` `NOW` | Must match when given the moment Excel calculated |
| Random | `RAND` `RANDBETWEEN` | Stays within its limits. In the comparison it moves whenever Excel's does. In the product it moves [only when someone asks](specs.md#spreadsheet-edits), and a recorded number never moves |
| Depends on the computer | `CELL` | Matches Excel where it describes the cell. For the place of the file it gives our title and never a folder |

| Test | What it covers | Size |
| --- | --- | --- |
| **Your models** | Real use, at real scale | 1,047,175 results |
| **Cases for each function** | Normal values, blanks, text, numbers stored as text, TRUE and FALSE, errors, whole columns, and the largest and smallest inputs | At least 12 for each function, and 60 for each that deals with bonds or dates between periods, so about 4,000 |
| **Random nested formulas** | `IF`, `AND`, `OR`, `IFERROR` and lookups inside each other, up to 64 levels | 10,000 |
| **Random edits** | Change a cell, recalculate only what depends on it, and compare with calculating everything | 10,000 edits on each model |
| **Files nobody looked at** | Public workbooks kept aside while the function is written | All that use it |

For the second and third tests, a script writes a workbook, Excel calculates and saves it, and we compare every cell. Those workbooks contain nothing from your models, so they can be kept in the repository.

LibreOffice also publishes test files for its functions, such as [51 for finance](https://github.com/LibreOffice/core/tree/master/sc/qa/unit/data/functions/financial/fods). They are useful for finding awkward cases. Where LibreOffice and Excel disagree, Excel is right.

**A function is finished** when every case is identical to Excel's answer, or the same to 14 digits with the same text in the cell. Where Excel has exactly zero, so must we. One function is one file. Excel's answers are kept in a separate file, as [codebase.md](codebase.md#one-edit-one-file) describes.

## Why not use an existing calculation library?

| Library | Licence | Why not |
| --- | --- | --- |
| [HyperFormula](https://www.npmjs.com/package/hyperformula) 4.0 | [Proprietary](https://github.com/handsontable/hyperformula/blob/master/LICENSE.txt) | We sell a licensed SDK, so we would need to buy the right to redistribute it |
| [Formula.js](https://www.npmjs.com/package/@formulajs/formulajs) 4.6 | MIT | Functions only. It has no cells, dependencies or recalculation |
| [IronCalc](https://www.npmjs.com/package/@ironcalc/wasm) 0.9 | MIT or Apache 2.0 | It is a separate engine in Rust that finds cells by position, so our permanent IDs, tracing and marks would not fit |
| [Univer's engine](https://www.npmjs.com/package/@univerjs/engine-formula) 1.6 | Apache 2.0 | It also finds cells by position. We learn from it, and copy nothing |

Writing your own engine usually goes wrong in two places: functions that nobody tested, and small Excel habits that nobody wrote down. The first is why Excel itself checks every function here. The second is why we test on real models early. Four such habits have already turned up.
