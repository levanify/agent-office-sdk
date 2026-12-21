# FN-CONFIDENCE · CONFIDENCE · Compatibility names

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `CONFIDENCE(alpha, standard_dev, size)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the two-sided normal confidence interval half-width. Multiply the positive upper critical point for tail area alpha/2 by the standard error. Require 0 < alpha < 1 and a positive population standard deviation. Truncate sample size toward zero and require at least one observation. Use the original unprefixed workbook spelling. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/confidence-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Neither the date system nor the current time affects numeric inputs.

## Acceptance and boundaries

- At alpha = 0.05 with standard deviation 2 and sample size 4, return approximately 1.959963984540054. Check fractional sizes and tiny alpha values without losing the tail probability. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use constant work and storage per scalar. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
