# FN-MODE_MULT · MODE_MULT · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `MODE.MULT(number1, [number2], ...)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Spill each most frequent repeated observation into a vertical column in order of first appearance. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/mode-mult-function).

Include zero. Ignore referenced text, logical values and empty cells. Propagate errors. Reject invalid arity with #VALUE!. Use numeric coercion for direct inputs. No repeated number gives #N/A. Export with _xlfn. Preserve the spill area and clear obsolete cells on recalculation. Refuse a blocked spill with #SPILL! and recover after clearing the obstacle. Check unusual tie and empty-input conventions separately against native workbooks.

## Acceptance and boundaries

- For 3, 2, 3, 2 return the column 3, 2. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use linear time and memory for counts and the resulting array. Keep all state local to the calculation. Depend on the typed function registry, editor help, sample traversal, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
