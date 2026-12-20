# FN-ATAN2 · ATAN2 · Math

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `ATAN2(x_num, y_num)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the direction of (x,y) in (−π,π]. Accept the x coordinate first. Return #DIV/0! at the origin. Avoid overflow at large coordinates. Express results in radians. Preserve the complex argument convention when sharing quadrant logic. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/atan2-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Neither the date system nor the current time affects numeric inputs.

## Acceptance and boundaries

- ATAN2(-1,1) is 3π/4. Compare independent Python math angles and degree conversions, including axes. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use constant work per element and deterministic arithmetic. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
