# FN-RANK_AVG · RANK_AVG · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `RANK.AVG(number, ref, [order])` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the mean of the one-based positions occupied by a tied value. The default order and zero mean descending. A nonzero order means ascending. Require a reference as for RANK.EQ. Return #N/A when the number is absent. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/rank-avg-function).

Collect numbers, including zero, in the reference. Ignore referenced text, logical values and blanks. Pass through errors. Coerce numeric scalar inputs using the workbook number rules. Return #VALUE! for invalid arity or unconvertible numeric arguments. Track edits throughout the reference and update the result. Preserve both the original workbook spellings and _xlfn prefixes for the dotted names.

## Acceptance and boundaries

- Among 4, 3, 3, 1 both occurrences of 3 have rank 2.5. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use linear time and storage in participating cells. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
