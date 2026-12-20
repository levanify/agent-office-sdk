# FN-GCD · GCD · Math

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `GCD(number1, [number2], ...)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Find the greatest common divisor of the truncated values, including zero. Reject any operand at or above 2^53. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/gcd-function).

Accept 1 to 255 arguments, including ranges and arrays. Reduce the entire input to one number. Follow the workbook aggregate rules for direct numeric text and logical values, skipping blanks and nonnumeric entries inside ranges. Propagate cell errors. Reject unconvertible direct text and missing arguments with #VALUE!. The formula parser refuses a 256th argument before calculation. Reject negatives before truncation and nonfinite results with #NUM!. Check these conventions separately with native inputs.

## Acceptance and boundaries

- GCD(0,84,30) returns 6 and GCD(0,0) returns 0. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Reduce each pair by Euclidean remainders with constant storage and logarithmic time per pair. Keep all state local to the calculation. Depend on the typed function registry, editor help, range traversal, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
