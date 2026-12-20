# FN-SKEW_P · SKEW_P · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `SKEW.P(number1, [number2], ...)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Measure asymmetry with the third central moment divided by the population standard deviation cubed. Export as _xlfn.SKEW.P. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/skew-p-function).

Reduce one to 255 arguments to a single value. Include direct logical values and numeric strings. Ignore text, booleans and blank cells inside ranges and arrays. Include zero. Propagate errors and return #VALUE! for invalid arity or invalid direct text. Fewer than three observations or zero spread gives #DIV/0!. Shifting or rescaling a sample by a positive factor must preserve its result within tolerance for representable inputs.

## Acceptance and boundaries

- The numbers 0, 0, 0, 1 give 2/√3. Reversing their order preserves the answer. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use linear time and linear space for numeric observations. Avoid sorting, materializing empty cells and raising unscaled magnitudes to high powers. Keep all state local to the calculation. Depend on the typed function registry, editor help, sample traversal, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
