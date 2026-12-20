# FN-MEDIAN · MEDIAN · statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `MEDIAN(number1, [number2], ...)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Average the middle pair for even sample sizes without losing finite answers to intermediate overflow. Keep the middle observation for odd sample sizes. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/median-function).

Include zero. Ignore referenced text, logical values and empty cells. Propagate errors. Reject invalid arity with #VALUE!. Keep the original direct argument rules. An empty sample gives #NUM!. Check unusual tie and empty-input conventions separately against native workbooks.

## Acceptance and boundaries

- The median of 1E308 and 1E308 is 1E308. The median of −1E308 and 1E308 is zero. Retain existing numeric and error fixtures and add an extreme midpoint case. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Preserve the existing sort cost of O(n log n) and linear storage. Keep all state local to the calculation. Depend on the typed function registry, editor help, sample traversal, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
