# FN-AGGREGATE · AGGREGATE · lookup

[Registered operation and WORK-F1](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `AGGREGATE(function_num, options, array, k)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. For options 16 through 19 use the same inclusive and exclusive percentile and quartile calculations as the individual functions. Preserve the existing selection of filtered, hidden and erroneous cells. Other summary codes retain their existing meaning. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/aggregate-function).

Return #VALUE! for a missing k and #NUM! for a requested position beyond the sorted values. Propagate input errors unless the selected option excludes them. Keep array output for an array of requested positions. Preserve original unprefixed workbook spelling.

## Acceptance and boundaries

- At option 6 with numeric input −1E308 and 1E308 and a skipped error, return median zero for all four selectors. Retain all independent fixtures and existing rules for invalid arguments. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use linear storage and O(n log n) time to sort included values. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
