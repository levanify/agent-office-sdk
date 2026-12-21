# FN-NORM_INV · NORM_INV · statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `NORM.INV(probability, mean, standard_dev)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Keep the existing quantile and probability checks. If scaling the standard quantile overflows before adding an opposing mean, factor out the deviation and return the representable result. Share the result with NORMINV. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/norm-inv-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Neither the date system nor the current time affects numeric inputs.

## Acceptance and boundaries

- For a 0.975 probability with mean −1E308 and deviation 1E308, the result divided by 1E308 is approximately 0.959963984540054. Check both signs and unrepresentable outputs. Retain the original registered cases. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use constant extra space. Retain the existing deterministic standard normal quantile calculation and ordinary arithmetic when scaling is finite. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
