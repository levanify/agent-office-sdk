# FN-HYPGEOM_DIST · HYPGEOM_DIST · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `HYPGEOM.DIST(sample_s, number_sample, population_s, number_pop, cumulative)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Evaluate the number of successes in a sample drawn without replacement from a finite population. Return the probability of exactly the given success count when cumulative is false or of no more than this many successes when true. Export with _xlfn.HYPGEOM.DIST. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/hypgeom-dist-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Truncate counts toward zero. Require a positive safe integer population N and both sample size n and population success count S between one and N. Require max(0, n−(N−S)) ≤ sample_s ≤ min(n,S). If there is exactly one possible count its probability is one. Confirm fractional boundaries and large counts against native Excel.

## Acceptance and boundaries

- Drawing two items from four with two successes gives probability 2/3 of exactly one success. The probability of at most one is 5/6. Include forced successes, whole-population samples and large integer coefficients. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use constant storage, logarithmic probability scaling and charged recurrence steps for the selected tail with a bound of 100000 steps. Refuse nonconvergence with #NUM!. Avoid enumerating the population or forming factorials. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
