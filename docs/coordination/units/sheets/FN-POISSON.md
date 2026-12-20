# FN-POISSON · POISSON · Compatibility names

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `POISSON(x, mean, cumulative)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the mass at a nonnegative event count, or the probability through that count when cumulative is true. Reject negative counts and negative means with #NUM!. Truncate fractional counts toward zero. At a zero mean all mass lies at zero. Keep the original unprefixed spelling in workbook formulas. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/poisson-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Neither the date system nor the current time affects numeric inputs.

## Acceptance and boundaries

- With mean 2, the probability of exactly two events is 2 exp(−2) and the probability of up to two is 5 exp(−2). Check large observations, small nonzero tails and probability bounds. Preserve representable answers even if an intermediate power or factorial exceeds the workbook limit. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Check the transition to large shapes against normalized Poisson mass sums at a mean of 100 million.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use constant storage and bounded iteration charged to the existing calculation budget. Avoid work proportional to an arbitrary count. Return an explicit numeric error on convergence failure. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
