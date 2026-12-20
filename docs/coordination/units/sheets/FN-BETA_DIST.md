# FN-BETA_DIST · BETA_DIST · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `BETA.DIST(x, alpha, beta, cumulative, [A], [B])` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Measure the beta distribution on a user-supplied interval [A,B] or the default [0,1]. Normalize x to a fraction of the interval. Return the regularized incomplete beta function when cumulative is true. Otherwise return its density divided by the interval width. Export as _xlfn.BETA.DIST. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/beta-dist-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Require both shapes positive and A ≤ x ≤ B with A < B. The cumulative probability is zero at A and one at B. At A the density is zero for alpha > 1, beta divided by the width for alpha = 1 and #NUM! for a singular density. Mirror the rule at B. Return #NUM! if the continued fraction fails to converge. Follow the [incomplete beta continued fraction and symmetry](https://dlmf.nist.gov/8.17#v).

## Acceptance and boundaries

- At x = 0.5 and shapes 2 and 3, the cumulative probability is 0.6875. The density is 1.5 and rescaling to [1,3] halves the density at x = 2. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use constant space and a charged continued fraction with a hard iteration limit. Choose the side of the distribution for stable convergence. Use logarithmic scaling when gamma products overflow. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
