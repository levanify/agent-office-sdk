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

### FN-IRR, FN-PMT, FN-PV · amount scale

Changing the unit of all cash amounts preserves the periodic return. With
growth factor `g = 1 + rate > 0`, the three flows −100, 90, 90 have the
single positive solution 1.5 of `100g² − 90g − 90 = 0`. For −100, 30, 10
the solution is 0.5. For −100, 90, −200 the discriminant is negative and
there is no return. Ending a two-payment schedule with zero changes none
of its discounted balance. Verify both date systems and sign reversal.

Validate timing against independent cash equations when inputs and the
answer are finite but intermediate balances exceed the numeric range. At
zero interest, four instalments retiring 10³⁰⁸ plus a final obligation of
10³⁰⁸ require −5 × 10³⁰⁷ each. At 200% per period, two payments made today
and one period later have a combined present-value factor of 1 + 1/3.
The payment on 10³⁰⁸ is −7.5 × 10³⁰⁷. A single immediate payment has no
discount and its opposite amount is its present value. Out-of-range final
values must still return an error. These are mathematical checks, separate
from independent Office certification.

### FN-XIRR and FN-IRR · search boundaries

The schedule −100, 90, −200 at annual intervals has no real root for
either return function. Multiplying all three inputs by 10³⁰⁵ leaves
the same strictly negative discriminant. A jump across a non-finite
discounted payment is insufficient evidence for a root. Check a valid
positive return on the same dates, sign reversal and both date systems.

For −100, 1, 1, 1 the balance is strictly decreasing as positive growth
increases, starting positive and ending negative. The unique negative
return must settle the independent polynomial `100g³ − g² − g − 1 = 0`.
The scale control −100, 90, −50 also has negative discriminant and fits
the test range up to a multiplier of 10³⁰⁶. Keep the solver budget and
the existing guess choices for schedules with multiple solutions.

## Focused evidence

The isolated cases at `28fe424e51b60af6376fb32b5cd63b1456ce2d69`
recorded six failures. The existing SDK path already passed its four
retained Excel examples. Each failing calculation has the actual
assertion stored in the [claims](claims.json) for SH-42 and its function.

At `20e4e9a46ac9d446d92d7ef8c3a53703f745b26d` all six pass.

- FN-IRR now keeps a two-payment loss when the last amount is zero. A
  bounded search over scaled amounts recovers the negative rate on steep
  schedules and checks both the total and discounted residual.
- FN-XIRR rejects the spurious −0.9499358381835881 returned when the
  discounted values crossed an overflow. The fallback search requires
  a finite candidate and a settled balance. The leading-zero native
  conflict above remains open.
- FN-PMT and FN-PV recover representable payments by scaling the monetary
  inputs after a non-finite result. Genuine out-of-range results still
  give `#NUM!`. FN-NPV was checked against a retained saved answer.
- The [SDK case](../../packages/checks/src/engines/finance-lifecycle.test.ts)
  verified catalog signatures, payment timing, recalculation, invalid
  returns, undo, redo, reopening, package checks and four formula caches.
  The [scale cases](../../packages/sheet/src/calculator/cash-scale.test.ts)
  include sign reversals and both workbook date systems.

The single-worker focused runner passed 13 tests across eight files,
including the prior return budgets and XLSX regression. The filtered
external-answer comparisons in `every-function.test.ts` passed 38 cases
for IRR, XIRR, PMT, PV, NPV, IPMT, PPMT, CUMPRINC, CUMIPMT, XNPV, RATE
and FV, including the two specific loss and leading-zero cases. Engine and
server strict types, focused repository rules, Bun lint, Oxlint and format
passed on the final sources. No protected data changed.

All six rows remain partial. The focused checks leave the editor,
transport and permission workflows, agent and concurrency evidence,
native certification, performance, independent combined execution and
the owner decision on leading-zero returns open.
