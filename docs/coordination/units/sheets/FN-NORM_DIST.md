# FN-NORM_DIST · NORM_DIST · statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `NORM.DIST(x, mean, standard_dev, cumulative)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Preserve the registered normal density and cumulative behavior, including failure on a nonpositive standard deviation. When subtracting the mean would overflow but the standardized difference fits, divide by the standard deviation before subtracting. Share the resulting path with NORMDIST. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/norm-dist-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Neither the date system nor the current time affects numeric inputs.

## Acceptance and boundaries

- With x = 1E308, mean = −1E308 and deviation = 1E308, the z score is 2. The upper cumulative probability is approximately 0.977249868051821. Verify the other sign and scaled density. Retain the original registered cases. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use constant extra space and bound work per input. Keep ordinary arithmetic when the difference is finite. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
