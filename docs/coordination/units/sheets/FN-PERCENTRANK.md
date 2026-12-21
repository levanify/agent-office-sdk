# FN-PERCENTRANK · PERCENTRANK · statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `PERCENTRANK(array, x, [significance])` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Use the first sorted position for an exact match. Interpolate between adjacent positions for intermediate values and return #N/A outside the observed range. Divide the zero-based position by n−1 and retain the legacy singleton result of 1. Truncate to the requested decimal digits, default three. Significance below one gives #NUM!. Preserve #N/A for an empty reference as recorded in the original native-boundaries.test.ts workbook case. Keep the separate #NUM! rule for the dotted names pending native comparison. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/percentrank-function).

Collect numbers, including zero, in the reference. Ignore referenced text, logical values and blanks. Pass through errors. Coerce numeric scalar inputs using the workbook number rules. Return #VALUE! for invalid arity or unconvertible numeric arguments. Track edits throughout the reference and update the result. Preserve both the original workbook spellings and _xlfn prefixes for the dotted names.

## Acceptance and boundaries

- For 1, 2 and 3 the middle rank is 0.5. Preserve interpolation between −1E308 and 1E308. Retain all independent Excel samples and add a focused regression for intermediate overflow. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use linear storage and O(n log n) time for sorting participating cells. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
