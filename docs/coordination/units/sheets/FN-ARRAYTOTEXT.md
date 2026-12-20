# FN-ARRAYTOTEXT · ARRAYTOTEXT · Text

[Registered operation and WORK-F1](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `ARRAYTOTEXT(array, [format])` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Render a row-major array as one text value. In concise format separate entries with a comma and space. In strict format enclose the array in braces and separate columns by commas and rows by semicolons. Omitted format and zero choose concise text. Format one quotes text and doubles embedded quotes. Boolean, numeric and error tokens remain unquoted. Export using _xlfn.ARRAYTOTEXT. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/arraytotext-function).

Use workbook general number formatting independent of cell style. Treat blank positions as empty tokens and empty strings as text. Convert input errors to their displayed text. Propagate errors in the format argument. Return #VALUE! for invalid arity, invalid text format, oversized output or any numeric format except zero or one. Broadcast format arrays. Validate blank handling, locale delimiters and precision independently in native Excel.

## Acceptance and boundaries

- A text value containing a double quote must retain that quote on strict rendering and formula parsing. Include booleans, error text, fractional numbers, punctuation, empty values and Unicode. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Bound each output at 32767 UTF-16 code units and stop as soon as a delimiter or value exceeds the limit. Traverse only the required input positions. Keep all state local to the calculation. Depend on the typed function registry, editor help, text length and general formatting, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
