# FN-TDIST · TDIST · Compatibility names

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `TDIST(x, deg_freedom, tails)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the upper Student t probability for one tail and the two-sided probability for two. Truncate tails to an integer. Reject any other count or negative x with #NUM!. Retain the compatibility spelling. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/tdist-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Truncate degrees toward zero and require a positive safe integer. Preserve exact probability symmetry at zero. Compare fractional degrees and invalid endpoint rules independently with native Excel.

## Acceptance and boundaries

- At x = 1 with one degree of freedom, return 0.25 or 0.5 for one or two tails respectively. Compare even and odd degrees and extreme tails independently. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use constant storage and the bounded beta continued fraction. Charge each iteration and avoid squaring large x before scaling. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
