# FN-FTEST · FTEST · Compatibility names

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `FTEST(array1, array2)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Compare the variances of two independent samples. Compute twice the smaller F tail at the sample variance ratio using each sample size minus one for its degrees of freedom. Swapping the samples must give the same probability. Preserve the compatibility spelling on export. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/ftest-function).

Reduce both arrays to one probability in [0,1]. Include zero and ignore text, logical values and blank cells in references. Treat the populations independently, allowing unequal lengths and unrelated shapes. Propagate errors in either input. Reject insufficient or excess arguments with #VALUE!. Fewer than two observations or zero variance in either sample gives #DIV/0!.

## Acceptance and boundaries

- For samples 0, 1, 2 and 0, 2, 4 the variance ratio is 1/4, the degrees are two each and the two-sided probability is 0.4. Retain small probabilities when an intermediate variance overflows or underflows. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Traverse each sample independently in linear time and space and charge continued fraction steps. Avoid forming unscaled squared observations or a direct ratio of overflowing variances. Keep all state local to the calculation. Depend on the typed function registry, editor help, sample traversal and beta probabilities, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
