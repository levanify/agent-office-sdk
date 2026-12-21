# FN-STDEV_P · STDEV_P · statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `STDEV.P(number1, [number2], ...)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Calculate the population standard deviation using the original scalar and range rules. Preserve small deviations when the observations have a large common offset. Avoid intermediate overflow in the mean and sum of squares. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/stdev-p-function).

Collect numeric values from each range or array, ignoring text, logical values and empty cells. Coerce direct number arguments using the existing aggregate policy. Propagate errors and return a single result. Reject missing arguments with #VALUE!, insufficient sample size with #DIV/0! and result overflow with #NUM!.

## Acceptance and boundaries

- For 100000000000000 plus the offsets {0,1,3}, expect √(14/9). For constant observations including 1E308 return zero. Retain existing independent examples. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use linear work and constant extra space after number collection. Keep all state local to the calculation. Depend on the typed function registry, editor help, sample collection, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
