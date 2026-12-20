# FN-STDEVPA · STDEVPA · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `STDEVPA(value1, [value2], ...)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the population standard deviation. Count referenced text as 0 and logical TRUE and FALSE as 1 and 0. Exclude empty cells. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/stdevpa-function).

Reduce 1 through 255 arguments, including arrays and ranges, to a single number. Include numeric zero. Coerce directly supplied numeric text and logical values. Pass through referenced errors. Refuse missing arguments or bad direct text with #VALUE! and propagate the parser limit above 255. Require at least 1 participating value or return #DIV/0!. Return #NUM! on result overflow. Verify mixed input rules against native results separately.

## Acceptance and boundaries

- The values 1, 3 and 5 give √(8/3). Check singleton, constant and signed inputs, mixed ranges and large offsets. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use linear work and storage in the supplied numbers. Follow the existing sparse range traversal and workbook calculation budget. Keep all state local to the calculation. Depend on the typed function registry, editor help, sample collection, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
