# FN-Z_TEST · Z_TEST · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `Z.TEST(array, x, [sigma])` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the upper normal probability of the observed sample mean under the hypothesized mean x. Divide the mean difference by the standard error sigma/√n. When sigma is omitted, estimate it using the sample standard deviation with denominator n−1. Evaluate the small tail directly. Export the modern spelling as _xlfn.Z.TEST. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/z-test-function).

Reduce the sample range to numeric observations. Include zeros and ignore referenced text, logical values and blanks. A sample with no numeric data returns #N/A. Propagate cell errors. Reject invalid arity or nonnumeric scalar text with #VALUE!. Use #DIV/0! for zero spread or fewer than two values when estimating sigma. A supplied positive sigma permits a single observation and constant samples. Treat a supplied zero as #DIV/0! and a negative sigma as #NUM! pending native confirmation. Broadcast the hypothesis and supplied deviation across arrays.

## Acceptance and boundaries

- The sample 1, 2, 3 tested at 2 returns 0.5. A mean ten standard errors above x has probability close to 7.61985302416047E-24. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use linear traversal and storage in the number of numeric observations. Keep sparse inputs sparse. Keep all state local to the calculation. Depend on the typed function registry, editor help, sample traversal and normal probabilities, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.

With a supplied sigma, preserve the hypothesis when positive and negative observations cancel. Opposing equal values have a mean of zero. For two such values, sigma one and x one the probability is approximately 0.9213503964748574. Reordering the observations must preserve the answer.
