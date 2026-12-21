# FN-F_DIST · F_DIST · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `F.DIST(x, deg_freedom1, deg_freedom2, cumulative)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Calculate the F distribution of a nonnegative variance ratio from two independent samples. Return the lower probability for cumulative TRUE or the density for FALSE. Export with _xlfn. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/f-dist-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Require x ≥ 0. Truncate both degrees of freedom toward zero. Each must be a positive safe integer. At x = 0 return zero probability. The density there is one for numerator degree two, zero at larger degrees and #NUM! at degree one. Check the native upper limits on degrees of freedom and singular density separately.

## Acceptance and boundaries

- At x = 1 with two degrees of freedom on each side the probability is 0.5. The density is 0.25. Check unequal degrees and extreme tails against independent distributions. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use the bounded incomplete beta series or continued fraction with charged iterations. Use constant space. Avoid overflowing the product of the variance ratio and numerator degrees. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
