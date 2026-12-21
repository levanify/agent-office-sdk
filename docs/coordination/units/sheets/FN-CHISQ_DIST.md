# FN-CHISQ_DIST · CHISQ_DIST · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `CHISQ.DIST(x, deg_freedom, cumulative)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Require a nonnegative observation. Truncate degrees of freedom toward zero and require 1 through 10^10. Return the probability through the observation when cumulative is true and the density otherwise. Use a gamma distribution with shape equal to half the degrees of freedom and scale two. A singular density at zero gives #NUM! pending native evidence. Write the _xlfn prefix in XLSX. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/chisq-dist-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Neither the date system nor the current time affects numeric inputs.

## Acceptance and boundaries

- For two degrees of freedom the right tail is exp(−x/2). Check both one and two degrees of freedom, large observations, fractional degrees and a small positive upper tail. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use constant storage and the bounded, budgeted gamma evaluation. Propagate explicit nonconvergence errors. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
