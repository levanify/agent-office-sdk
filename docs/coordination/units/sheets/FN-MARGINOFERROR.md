# FN-MARGINOFERROR · MARGINOFERROR · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `MARGINOFERROR(range, confidence)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. For numeric sample observations compute a two-sided Student t confidence interval half-width from the sample deviation divided by the square root of the count, multiplied by the critical value with one fewer degree of freedom. See the [Google Sheets reference](https://support.google.com/docs/answer/12487850). This extension preserves its unprefixed spelling in XLSX. Warn in the picker that a compatible calculation engine is required on export. Native Excel evaluation is unverified.

Include zero values. Ignore text, logical values and blanks in ranges. Fewer than two observations return #DIV/0!. Require a nonconstant sample and confidence strictly between zero and one or return #NUM!. Coerce numeric limits and lift them over arrays. Propagate errors, with #VALUE! for invalid arity or text limits. Verify native behavior for constant samples separately.

## Acceptance and boundaries

- With the observations 0 and 2 and confidence 0.5, the margin is 1. Compare against trigonometric, algebraic and numerical integrals for distinct sizes, offsets and scales. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use linear storage for the numeric observations and bounded, charged inverse beta iterations. Keep the confidence input directly when its complement rounds to one. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
