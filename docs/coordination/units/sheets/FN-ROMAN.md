# FN-ROMAN · ROMAN · Math

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `ROMAN(number, [form])` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Render whole values in the range 0 through 3999 using descending Roman symbols. Zero produces an empty string. Truncate positive fractional input. Use classic form by default or for TRUE, simplified form for FALSE, and the specified intermediate compression for numeric forms 0 through 4. Return #VALUE! outside the allowed range. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/roman-function).

Apply spreadsheet scalar coercion, pass through input errors and return #VALUE! for invalid arity. Broadcast over array and range inputs. Keep _xlfn.ARABIC and unprefixed ROMAN in exported formulas. Check nonstandard subtractive text, whitespace and fraction conventions separately against Excel.

## Acceptance and boundaries

- The five forms of 499 are CDXCIX, LDVLIV, XDIX, VDIV and ID. Compare the classical form against an independent digit table and exercise round trips for all forms. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use a fixed seven-symbol alphabet. Bound output and work by the allowed input range. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
