# FN-CHITEST · CHITEST · Compatibility names

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `CHITEST(actual_range, expected_range)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Test the observed frequencies against the supplied expected frequencies. For paired numeric entries, sum (observed−expected)²/expected. Evaluate its chi-square upper tail directly. Use (rows−1)(columns−1) degrees of freedom for rectangular tables and length−1 for row and column vectors. Preserve the compatibility name in workbook XML. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/chitest-function).

Reduce two matching tables to one probability. Require identical dimensions with at least two positions, otherwise #N/A. Propagate cell errors. Invalid arity gives #VALUE!. Ignore pairs with text, logical or blank cells. Keep zero observations. A numeric pair with zero expected frequency returns #DIV/0!. A negative expected frequency gives #NUM!. Require at least one usable pair or return #N/A. Keep degrees of freedom tied to the table dimensions. Check incomplete tables, shape mismatches and negative inputs independently with native Excel.

## Acceptance and boundaries

- For observations 1, 2, 3 against expected values 2, 2, 2, the statistic is one and the probability is exp(−1/2). Equal tables return one. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Traverse corresponding pairs once after error checks. Reuse the bounded, charged chi-square tail. Avoid building a second dense table. Keep all state local to the calculation. Depend on the typed function registry, editor help, paired sample traversal and chi-square probabilities, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
