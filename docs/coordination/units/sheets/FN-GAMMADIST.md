# FN-GAMMADIST · GAMMADIST · Compatibility names

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `GAMMADIST(x, alpha, beta, cumulative)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the density on the positive axis, or the cumulative probability when cumulative is true. Require x ≥ 0, a positive shape alpha and positive scale beta. At x = 0 return cumulative zero. Density at zero is 1/beta when alpha is one, zero when alpha exceeds one, and #NUM! for a singular density pending native confirmation. Keep the original unprefixed spelling in workbook formulas. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/gammadist-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Neither the date system nor the current time affects numeric inputs.

## Acceptance and boundaries

- With shape 1 and scale 2, match the exponential distribution with rate 0.5. With shape 0.5 and scale 1, the probability at x is erf(√x). Check large observations, small nonzero tails and probability bounds. Preserve representable answers even if an intermediate power or factorial exceeds the workbook limit. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Check the transition to large shapes against normalized Poisson mass sums at a mean of 100 million. For x = 3E−200, shape 0.5 and scale 1E124, preserve the finite density and small cumulative probability even if the ratio loses significant digits.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use constant storage and bounded iteration charged to the existing calculation budget. Avoid work proportional to an arbitrary count. Return an explicit numeric error on convergence failure. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
