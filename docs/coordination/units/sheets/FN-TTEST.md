# FN-TTEST · TTEST · Compatibility names

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `TTEST(array1, array2, tails, type)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Compare two sample means with a nonnegative t statistic. Type 1 compares differences in corresponding pairs. Type 2 uses pooled sample variance. Type 3 uses separate sample variances and Welch–Satterthwaite degrees of freedom without truncating that derived value. Return the upper probability for one tail and twice that probability for two. Preserve the compatibility spelling. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/ttest-function).

Include zeros. Skip text, logical values and blanks inside samples. For paired samples require equal position counts or return #N/A and discard pairs containing a nonnumeric cell. Propagate errors. Truncate tails and type to integers. Require one or two tails and type 1, 2 or 3, otherwise return #NUM!. Return #VALUE! for invalid arity or invalid scalar text. Fewer than two usable observations per sample or zero standard error gives #DIV/0!. Check native conventions for empty pairs and one constant sample independently.

## Acceptance and boundaries

- Samples 1, 2 and 2, 4 have differences −1, −2. For two tails and type 1 the probability is twice arctan(1/3) divided by π. Swapping inputs preserves the answer. Test unrelated lengths, large offsets and scales with independent references. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Traverse each input linearly with storage proportional to the observations. Use the bounded beta tail and charge its continued fraction steps. Avoid directly squaring large unscaled values. Keep all state local to the calculation. Depend on the typed function registry, editor help, sample traversal and beta probabilities, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
