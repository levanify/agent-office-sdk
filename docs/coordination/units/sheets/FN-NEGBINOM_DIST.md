# FN-NEGBINOM_DIST · NEGBINOM_DIST · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `NEGBINOM.DIST(number_f, number_s, probability_s, cumulative)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Count failures before the requested number of independent successes. Return the probability of exactly this many failures when cumulative is false. When true, include every smaller count. Export using _xlfn.NEGBINOM.DIST. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/negbinom-dist-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Truncate the counts toward zero. Require nonnegative failures, at least one success, safe integer counts and probability in [0,1]. With success probability zero, finite counts have probability zero. With certain success, all mass is at zero failures. Check fractional boundaries independently against native Excel. Preserve the near-one decimal complement convention.

## Acceptance and boundaries

- At probability 0.5, exactly one failure before two successes has mass 0.25. The cumulative probability is 0.5. Verify event counts from exact rational outcome enumeration. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use the scaled beta kernel for interior masses and the bounded incomplete beta evaluation for cumulative probabilities. Use constant memory and charge continued fraction steps. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
