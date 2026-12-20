# FN-PROB · PROB · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `PROB(x_range, prob_range, [lower_limit], [upper_limit])` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Sum the probabilities attached to outcomes between both limits inclusive. Without an upper limit, sum every occurrence equal to the lower limit. A missing lower limit defaults to zero. An interval with the upper limit below the lower limit is empty. Retain the unprefixed spelling. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/prob-function).

Pair equally sized inputs in row order. Different counts of positions return #N/A. Propagate input errors. Skip positions with a blank or nonnumeric entry. A usable probability outside (0, 1] or a compensated total unequal to one returns #NUM!, even if the queried interval excludes that entry. Coerce scalar limits under workbook rules and broadcast range limits. Invalid arity or nonnumeric limit text returns #VALUE!. Validate empty inputs, omitted limits, reversed bounds and native rounding conventions separately.

## Acceptance and boundaries

- For values 2, 2, 5 with probabilities 0.125, 0.5, 0.375, the probability at 2 is 0.625 and the interval from 2 through 5 has probability one. Verify against exact integer histograms and a large collection of equal weights. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Traverse aligned populated pairs linearly. Limit working storage to numeric pairs and use compensated summation for total and included probability. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
