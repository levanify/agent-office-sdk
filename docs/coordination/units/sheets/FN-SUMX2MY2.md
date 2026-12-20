# FN-SUMX2MY2 · SUMX2MY2 · Math

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `SUMX2MY2(array_x, array_y)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Sum x² − y² over corresponding numeric entries of the two arguments. Return one number. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/sumx2my2-function).

Require two arrays, ranges or single values. Check for input errors and pass them through. Return #N/A if the two arrays have different element counts. Pair equal counts in row order even when shapes differ. Ignore a pair when either side is blank, text or logical. Include zero. An empty sum is zero. Return #VALUE! for wrong arity and #NUM! for overflow. Check shape and type conventions against native Excel separately.

## Acceptance and boundaries

- For x = {1,2} and y = {3,4} the result is -20. Verify negative values, fractions, equal inputs, unequal sizes, gaps and mixed types. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Scan pairs once after error checks. Avoid expanding a blank tail of full-column references. Use existing calculation size limits. Keep all state local to the calculation. Depend on the typed function registry, editor help, pair traversal, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
