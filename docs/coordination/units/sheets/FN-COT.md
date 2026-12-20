# FN-COT · COT · Math

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `COT(number)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the cotangent of a finite radian argument. Preserve the sign and quadrant near axes. Reject absolute inputs of 2²⁷ or larger. Return #DIV/0! at zero. Keep the existing complex-number evaluation policy independent. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/cot-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Neither the date system nor the current time affects numeric inputs.

## Acceptance and boundaries

- COT(PI()/4) is one to working precision. Compare independent Python math results at positive, negative, tiny and large inputs and near multiples of π/2. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use bounded argument reduction for binary64 and a fixed number of series terms. Use no platform-dependent transcendental calls. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
