# FN-TRIMMEAN · TRIMMEAN · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `TRIMMEAN(array, percent)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Exclude the largest and smallest floor(n × percent / 2) observations and average the rest. Disallow percent outside [0,1] with #NUM!. An empty retained set gives #DIV/0!. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/trimmean-function).

Include zero. Ignore referenced text, logical values and empty cells. Propagate errors. Reject invalid arity with #VALUE!. Check unusual tie and empty-input conventions separately against native workbooks.

## Acceptance and boundaries

- At percent 0.5, 1, 2, 3, 100 gives 2.5. Keep constant values at 1E308 finite. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Sort once with linear storage and O(n log n) work. Keep all state local to the calculation. Depend on the typed function registry, editor help, sample traversal, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
