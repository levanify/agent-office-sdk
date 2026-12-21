# FN-MUNIT · MUNIT · Math

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `MUNIT(dimension)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return an identity matrix of the requested order. Truncate positive dimensions toward zero. Return #VALUE! when the resulting dimension is not positive or the value cannot be converted to a number. Propagate cell errors and use normal spill collision handling. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/munit-function).

Require exactly one argument. Reject missing or extra arguments with #VALUE!. Reuse worksheet reference tracking and existing matrix and spill rules. Keep the input unchanged. Compare numerical accuracy and fractional dimensions separately with native Excel.

## Acceptance and boundaries

- MUNIT(3) spills a three by three block with diagonal ones and zeros elsewhere. Verify dimensions, entries and sum, matrix multiplication, obstruction recovery, shrinkage and cleanup. Export with the _xlfn. prefix. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Reuse the sheet block allocation limit. Spend work proportional to the element count and never allocate outside the existing bounds. Keep all state local to the calculation. Depend on the typed function registry, editor help, matrix and block operations, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
