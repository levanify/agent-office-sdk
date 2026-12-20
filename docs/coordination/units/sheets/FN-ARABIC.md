# FN-ARABIC · ARABIC · Math

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `ARABIC(text)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Decode upper or lowercase Roman symbols, including the concise forms produced by ROMAN. Ignore outer spaces. Allow a leading minus and handle an empty input as zero. Reject unknown symbols, numeric input and text longer than 255 characters with #VALUE!. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/arabic-function).

Apply spreadsheet scalar coercion, pass through input errors and return #VALUE! for invalid arity. Broadcast over array and range inputs. Keep _xlfn.ARABIC and unprefixed ROMAN in exported formulas. Check nonstandard subtractive text, whitespace and fraction conventions separately against Excel.

## Acceptance and boundaries

- Decode MMXI as 2011, each representation of 499 as 499 and 255 occurrences of M as 255000. Confirm the one-character overflow is refused. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use linear work over at most 255 symbols and constant auxiliary space. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
