# SH-51 · Filtered running totals, parent shares and rank

Apply the measure after filtering and grouping. Use the grouped row as the parent for share of row, the column subtotal for share of column, and the filtered grand total for share of total. For competition rank, order each column separately and leave the bottom totals row unranked. Running totals use the sorted visible columns, carry amounts through empty groups and retain the independent subtotal.

Use a filtered cancellation case. A has sales of 10,000,000,000,000,000, 1 and −10,000,000,000,000,000 across Q1 to Q3. Exclude an unrelated Q2 row. The third cumulative result and its subtotal must both be 1. Keep the running total linear in the number of displayed cells and retain existing error, missing group and overflow handling.

Use a second fixture with A at 4 plus 6, B at 4 plus 6 and C at 2 plus 3. Filter out a large B sale. The first row has shares 0.4 and 0.6 of its parent, and running values 4 and 10. Each ranked column has ranks 1, 1 and 3. Check source rows, invalid operations, repeating the same change, persistence and authorization. Verify editor controls and compare the installed client, HTTP and MCP. Keep editable native export, performance and release checks distinct.

## Shared regression scope

The first SH-51 failure at `66244abe` showed both the third cumulative amount and the grouped subtotal as 0. The pivot group also loses the small term when a later large term cancels the first. Check the shared accumulator separately. A source with Q1 amounts 10,000,000,000,000,000, 1 and −10,000,000,000,000,000 should give a subtotal of 1 under both a member filter and a 2024 date window. A second linked pivot should double it to 2 with a calculation on the grouped sales, and its linked chart must show 2. Widen the date range, clear the member selection and verify the restored amounts across undo, redo and saved state.

This case covers the common summation path for SH-49, SH-50, SH-52, SH-53, SH-54 and SH-56. The remaining requirements for each ID stay separate.

## Independent menu access

An editor with the pivot operation enabled and table operations disabled must still be able to open the pivot panel directly from Insert. The first browser attempt timed out waiting for the unrelated Table menu item. Require an explicit Pivot table item and check that table creation and removal controls stay unavailable. Keep the existing Table route for users with table access. Preserve all server permission checks.

## Focused results

The grouped sum compensated the wrong operand and the running total used ordinary addition. Both now use the same incremental compensated sum in `pivot-measures.ts` and `pivot-report.ts`. The model cannot depend on the higher-level formula library. The existing formula implementation in `values/compensated-sum.ts` is unchanged. The pivot accumulator uses its larger-operand-first correction in a single pass.

- [Running case](evidence/sh-51-66244abe-red.json) found 0 instead of 1 in both the last quarter and total before `82fdf3f7`.
- [Linked case](evidence/sh-52-3630ac0e-red.json) found grouped sales and calculated values of 0 instead of 1 and 2. The same regression is bound to each affected row. This is specific regression evidence for SH-49, SH-50, SH-52, SH-53, SH-54 and SH-56.
- [Menu case](evidence/sh-51-0951b03b-red.json) found zero Pivot table entries with pivot operations enabled and table editing absent. The same test invocation included a separate client suite committed at `1dc92b2d`. Run just the isolated browser file at `0951b03b` to reproduce the menu failure.

On `b143de8c`, 33 tests in 14 files passed with 478 assertions. Browser, engine and server strict types, lint and formatting passed. [54 SH-51 observations](evidence/sh-51-b143de8c-integration.json) matched on the installed client, HTTP and MCP. The [SH-49](evidence/sh-49-b143de8c-integration.json) and [SH-50](evidence/sh-50-b143de8c-integration.json) comparisons were repeated against the corrected sums. Numbers-only XLSX retained the corrected value. Native editable projections, performance and combined release evidence remain open. The shared fetch contract revision still requires coordinated reconciliation.
