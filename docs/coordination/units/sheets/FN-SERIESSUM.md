# FN-SERIESSUM · SERIESSUM · Math

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `SERIESSUM(x, n, m, coefficients)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Calculate a finite sum with a coefficient for every power. At zero-based position i the term is coefficient[i] × x^(n + i × m). Preserve the sign and fractional part of exponents. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/seriessum-function).

Use numeric coercion and existing scalar broadcasting for x, n and m. Read the numeric coefficient array or range in row order as one set of terms. Pass cell errors through. Reject nonnumeric coefficients and missing arguments with #VALUE!. Use workbook power errors for invalid domains, division by zero and overflow. Confirm native behavior separately for zero bases, missing entries and logical values.

## Acceptance and boundaries

- For x = 2, n = 0, m = 1 and coefficients {1,2,3}, return 17. Check negative and fractional exponents, a zero step and a geometric series. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use linear work in coefficient count. Charge each term and keep normal workbook bounds on the coefficient block. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
