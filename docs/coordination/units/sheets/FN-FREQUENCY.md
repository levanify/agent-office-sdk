# FN-FREQUENCY · FREQUENCY · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `FREQUENCY(data_array, bins_array)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Count numeric observations in right-closed intervals. Each bin has an inclusive upper bound. Add a final row above the largest bound. Preserve supplied bin order by returning counts at original indices after ordering bounds. Assign equal thresholds to their first occurrence. Empty bins give a single total. Empty data gives all zeros. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/frequency-function).

Include zero. Ignore referenced text, logical values and empty cells. Propagate errors. Reject invalid arity with #VALUE!. Preserve the spill area and clear obsolete cells on recalculation. Refuse a blocked spill with #SPILL! and recover after clearing the obstacle. Check unusual tie and empty-input conventions separately against native workbooks.

## Acceptance and boundaries

- For values 1, 2, 2 and 5 and bins 1 and 2 return 1, 2, 1 as a vertical array. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Sort b bounds once and locate each observation by binary search in O(log(b+1)) time. Keep storage proportional to the bins. Keep all state local to the calculation. Depend on the typed function registry, editor help, sample traversal, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
