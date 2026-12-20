# FN-WEIBULL · WEIBULL · Compatibility names

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `WEIBULL(x, alpha, beta, cumulative)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Use a Weibull distribution with positive shape alpha and positive scale beta. At zero return density zero for shape above one and 1/beta for shape one. Treat the singular density for shape below one as #NUM! pending native evidence. Require x ≥ 0. If cumulative is true return the probability accumulated from zero to x. Otherwise return the probability density. Use the original unprefixed XLSX spelling. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/weibull-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Neither the date system nor the current time affects numeric inputs.

## Acceptance and boundaries

- At shape 1 and scale 2 match the exponential distribution with rate 0.5. Check tiny nonzero probabilities, far tails, invalid scales, arrays and mixed magnitudes. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use constant work and memory per scalar. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
