# SH-42 · Cash flows, payments and returns

## V1 baseline

Start at `ba3267167e21b2904f82e8ede96e778257723b0a`. Keep the original
[calculation contract](n05-calculations.md), every saved answer and all
comparison thresholds. Verify end-of-period and start-of-period payments,
present value and recurring and dated returns separately. Exercise the public
workbook session, recalculate after editing inputs, undo and redo, save the
workspace and check the exported and reopened XLSX.

### FN-XIRR · leading zero remains a reference conflict

The retained Excel 16.118 formula diagnostic has independent controls at
positions 1 and 14. Both are 42. Both the default and 0.2 guesses return
2.98023223876953 × 10⁻⁹ for zero on day 40000, −100 on day 40100 and 110
on day 40465. Removing the initial zero gives 0.09999999404.

The initial zero changes the discount origin. The discounted balance is
`(-100 + 110 / (1 + rate)) / (1 + rate)^(100 / 365)`. Its only root above
−1 is 0.1. With 48-decimal-digit arithmetic the two retained near-zero rates
each leave 9.999999664009435 outstanding. Without the leading zero the
retained rate leaves about 0.000000542. Preserve the explicit true-root test
in [every-function.test.ts](../../packages/sheet/src/calculator/every-function.test.ts).
The independent controls identify a conflict with the retained Excel answer.
They supply no basis to introduce a non-root rate. The native decision is
open. No new Excel trial was performed.

The retained literal grid has SHA-256
`9f4654484675a8dbeb703b5dd7c2528097df8362c48d9c997d66ab6dbaa47917`
and the answer file
`1b9056cb74871b624b5c77029b84999dd4c1934b839997bc33554a127766b1b6`.
These are application-level diagnostics, separate from an independently
saved workbook comparison.

### FN-IRR, FN-PMT, FN-NPV, FN-PV · ordinary workbook operations

Select original Excel workbook examples from the retained
[answer table](../../packages/sheet/src/calculator/excel-cases.data.ts).
Apply the existing twelve-significant-digit judge independently to each
function. Inspect the saved cell caches before re-importing. Change the
payment timing, verify the payment relationship, and exercise recovery of
the original results. Compare the periodic return with the discounted
payments and verify rejection of one-sided flows.
