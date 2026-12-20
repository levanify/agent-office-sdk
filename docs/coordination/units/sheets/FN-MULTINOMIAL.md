# FN-MULTINOMIAL · MULTINOMIAL · Math

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `MULTINOMIAL(number1, [number2], ...)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Count arrangements of objects grouped into distinct categories. Divide the factorial of the sum by the product of the factorials mathematically, avoiding direct factorial overflow. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/multinomial-function).

Accept 1 to 255 arguments, including ranges and arrays. Reduce the entire input to one number. Follow the workbook aggregate rules for direct numeric text and logical values, skipping blanks and nonnumeric entries inside ranges. Propagate cell errors. Reject unconvertible direct text and missing arguments with #VALUE!. The formula parser refuses a 256th argument before calculation. Reject negatives before truncation and nonfinite results with #NUM!. Check these conventions separately with native inputs.

## Acceptance and boundaries

- MULTINOMIAL(2,3,4) returns 1260. A single nonnegative group has one arrangement. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Accumulate the product of binomial coefficients. Charge coefficient work to the workbook and stop on overflow. Keep all state local to the calculation. Depend on the typed function registry, editor help, range traversal, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
