# FN-BETAINV · BETAINV · Compatibility names

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `BETAINV(probability, alpha, beta, [A], [B])` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Find the quantile whose beta cumulative distribution equals the supplied probability. Scale the answer onto [A,B], defaulting to [0,1]. Keep the compatibility spelling on export. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/betainv-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Require positive shape parameters, 0 < probability ≤ 1 and A < B. Return B for probability one. Keep endpoint errors subject to native comparison. When the probability above one half round trips to a 15-place decimal, calculate its complement in integer decimal units. Otherwise retain the binary complement. Return #NUM! when the beta probability cannot converge.

## Acceptance and boundaries

- With shapes 2 and 3, probability 0.6875 gives 0.5 or 2 in [1,3]. A symmetric distribution has its median at the midpoint. Check both tails against independent polynomial roots and half-shape identities. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use constant working memory and at most 72 charged bisections with the bounded beta distribution. Prefer the smaller probability and preserve the endpoint distance when applying the interval scale. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
