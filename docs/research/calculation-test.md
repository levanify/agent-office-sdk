# Can our own engine match Excel?

Tested 18 December 2026 on the 12 unique models in `test-files/`. To repeat it, see [experiments/calculation](../../experiments/calculation/README.md).

## Answer

**It looks possible, for the way these models use Excel.** A small throwaway calculator worked out 1,045,333 results. 1,044,579 are identical to Excel's, and the other 754 agree to at least 10 digits. Another 1,842 are Excel's saved values, copied because nobody could calculate them: data add-ins and file paths. A further 6,411 were calculated from a copied value, so 1,038,922 owe nothing to a saved answer, apart from the loops described below.

The sample is narrower than the count suggests. The 12 models are versions of four companies' models from one bank. Counting the same formula in the same cell with the same result once, there are 347,136 different ones.

| Compared with the result Excel saved | Results | Share of those calculated |
| --- | --- | --- |
| Identical, to the last bit | 1,044,579 | 99.928% |
| Same to 14 or 15 digits | 652 | 0.062% |
| Same to 10 digits or more. The largest gap is 1 part in 10 billion | 102 | 0.010% |
| **Different** | **0** | **0%** |
| Copied, so not compared | 1,842 | |

The total is 1,047,175: 1,047,067 formulas, plus 108 cells filled by an array formula next to them. The table splits all of them, and the script stops if the groups do not add up.

The 102 have two causes. 54 come from `RATE`, where Excel searches for an answer and probably stops a little early. The other 48 subtract two nearly equal numbers, which magnifies a difference in the last digit.

## Four rules we had to learn

Without these four rules, 3,354 results go wrong. Excel's function pages do not make them obvious. The last column shows how many go wrong without each one.

| Rule | Example | Results affected |
| --- | --- | --- |
| In `SUMIF`, `SUMIFS`, `AVERAGEIF` and `AVERAGEIFS`, looking for a number also finds text that reads as that number | `SUMIFS` looking for `2021` finds a cell holding the text "2021" | 2,869 |
| If the last step of a formula is `+` or `-`, a tiny leftover becomes exactly zero | `0.3-0.2-0.1` gives 0 | 417 |
| A negative number has a real cube root | `(-8)^(1/3)` is -2, where most languages do not give a number | 60 |
| A sheet with an old Lotus 1-2-3 setting treats text as zero | `10-"-"` is 10 on that sheet, and `#VALUE!` elsewhere | 4 |

We measured the second rule. Excel kept the leftover when it was up to 49 binary places below the larger input (162 cases), and gave zero from 50 places (312 cases). There were no exceptions. Almost all of the 162 come from one company's model, so more examples are needed. Brackets around the whole formula, or using `SUM`, switch the rule off in our version. That still has to be checked in Excel.

## How we know the test is sound

- **It does not read the answers.** Starting every formula from zero gives the same results, apart from the circular loops described below. The calculator reads a saved answer in only one place, for add-ins and `CELL`, and it records every cell that does, however deep inside a formula.
- **Wrong saved answers do not spread unnoticed.** We replaced every copied value with a wrong one. 8,079 results changed, and every one of them relies on a copied value.
- **It notices mistakes.** We broke each of the 29 functions on purpose, one at a time. Between 4 and 324,009 results went wrong each time. The run fails if any of these changes goes unnoticed. `CELL` results are copied, so 28 functions are really tested, not 29.
- **The date does not come from the answers.** An earlier version took the date for `TODAY` from the cells it was checking. It now comes from the day the file was last saved, in New York time, and all 37 formulas still match. In universal time, 18 results would be wrong.
- **Two things are copied from the answers.** They are the file path from `CELL` (8) and the results of data add-ins (1,834). In total 8,245 results are, or rely on, an add-in result.

## Circular models can have more than one answer

Three models allow circular formulas. Two of them contain loops: three loops of two cells each. In all, 349 cells are in a loop or depend on one.

Starting from the values Excel saved, every loop stays on Excel's answer. This is a weaker test than the others, because it starts from the answer. Starting from zero, one model settles on Excel's answer. The other settles somewhere else, with 305 cells different even after 100 passes. So a loop's result can depend on where it starts. We have not checked what Excel itself does from zero.

This affects the design:

- We open a file with its saved values, as Excel does.
- The server calculates loops and records the results with each change. Browsers show the server's values. Otherwise two people, or a replay of the history, could show different numbers.

## What reviewers found in it

The calculator gave wrong answers that the models do not show. Each is fixed, and [56 small checks](../../experiments/calculation/README.md) by hand cover them:

- A number typed far outside a table, and arrays of different sizes.
- The old price of an add-in, used in a calculation without a word.
- A formula that was saved without an answer. It counted as zero, and once it gave a missing result a value. Now it is missing, and so is everything that needs it.
- The error `#N/A` and the text "#N/A" were taken for the same thing.

None of them moved a result in the 12 models. That shows how little a perfect score on one set of files proves.

## How far one edit reaches

We changed 400 typed numbers in the largest model, one at a time. Half of them moved nothing. On average 326 results moved, and 13,815 at most.

We then wrote down each change in full, as the product would record it: who and when, the edit, every result that moved with its state, and the undo with the old results. Compressed, half of them take under 0.3 KB, 95 of 100 under 12 KB, the average is 7 KB, and the largest is 297 KB. These are one typed number each, in one model. A pasted block or a sorted sheet takes more, and we have not measured those. So history can keep the numbers themselves, and no old engine is needed to show them again.

An earlier version of this page said 75 KB at most. It counted only the numbers that moved, without their IDs, states and undo. A reviewer noticed.

## Speed

On the largest model, with 134,381 formulas, on an Apple M4 with Node 22:

| Stage | Time | Target in the plan |
| --- | --- | --- |
| Read the file | 0.16 to 0.34 seconds | 5 seconds, including drawing the first sheet |
| Prepare the formulas | 0.20 to 0.30 seconds | |
| First full calculation | 0.03 to 0.05 seconds | 0.2 seconds |
| Later full calculations | 0.01 to 0.03 seconds | 0.2 seconds |

These come from several days and a busier or quieter computer. Over all 12 models, the slowest first calculation we ever saw was 0.078 seconds. The last run is in `experiments/calculation/results.json`.

This is plain JavaScript in Node, which is what TypeScript becomes. It is far inside the target. It did not draw, save or track edits. The longest chain of formulas waiting for each other is 248, and 1 MB of memory for nested calls is enough. Each run calculates all the models twice, with 4 MB and with 1 MB, and the results are the same.

The real engine will be slower than this. It also has to track dependencies, permanent IDs and styles, and browsers are slower than this Mac.

## What this does not prove

- **The other date system.** Some older files count dates from 1904. None of these models does, and our calculator ignores the setting, so it would give wrong dates.
- **Other functions.** Cell formulas in these models use 29 of Excel's roughly 500 functions. [formula-coverage.md](../formula-coverage.md) covers the rest.
- **Other ways of using the same functions.** Every `MATCH` and `VLOOKUP` here looks for an exact match, so finding the nearest value is untested. So are conditions with text or wildcards, whole-column references, and calculations on whole arrays inside `SUMPRODUCT`. Our version also fails on dates typed as text, such as `"1/1/2021"+0`, which Excel accepts.
- **Nested `IF`s.** These models never put one `IF` inside another. We checked 64 levels by hand, the most Excel allows, but not against Excel.
- **New files.** We found the rules on the same files we tested with. Another bank's models may reveal more.
- **Rules these models never test.** A reviewer found three wrong answers by reading the code: `SUMIFS` with ranges of different shapes, `OFFSET` past the last row, and `INDEX` outside a list. A million matching results had not shown them. They are fixed, and `nested.mjs` checks them. The same reviewer later found two more: a number typed far outside a table changed the result of `OFFSET`, and two arrays of different sizes gave a short answer instead of `#N/A`. Both are fixed too, and the run now types such a number into every model. There are surely more, which is why unit 1.3 tests files that nobody looked at.
- **Editing.** This recalculates everything. Recalculating only what changed is a separate piece of work, with its own test in unit 1.3.
- **Number formats.** The values match. How they are displayed was not tested.
- **Easy cases.** 122,610 of the matches are errors, such as `#REF!`. Another 76,413 are zeros, and 227,896 formulas only copy another cell.
