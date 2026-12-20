# FN-MDETERM · MDETERM · Math

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `MDETERM(array)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the signed determinant of a square numeric block, including one cell. A zero pivot column after row selection gives zero. Propagate cell failures and return #VALUE! for nonsquare, blank or nonnumeric input. Report nonfinite results as #NUM!. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/mdeterm-function).

Require exactly one argument. Reject missing or extra arguments with #VALUE!. Reuse worksheet reference tracking and existing matrix and spill rules. Keep the input unchanged. Compare numerical accuracy and fractional dimensions separately with native Excel.

## Acceptance and boundaries

- For {1,2;3,4} return −2. Swapping two rows reverses the sign. Compare exact small integer matrices with signed permutation sums. Include row swaps, singular and triangular inputs, decimal cells and large mixed scales. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Budget cubic work before elimination. Keep quadratic scratch space. Use partial pivoting and avoid overflowing an intermediate diagonal product when the final value is finite. Keep all state local to the calculation. Depend on the typed function registry, editor help, matrix and block operations, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
