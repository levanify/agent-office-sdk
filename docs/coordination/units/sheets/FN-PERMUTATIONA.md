# FN-PERMUTATIONA · PERMUTATIONA · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `PERMUTATIONA(number, number_chosen)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Count ordered selections with replacement using n raised to k. Longer selections than the supply are valid. One choice can repeat indefinitely. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/permutationa-function).

Reject negative supply before truncation. Truncate the length before checking its sign. Zero supply yields 0 for a positive length and 1 for zero length, including (0,−0.8). Truncate fractional counts toward zero.

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Neither the date system nor the current time affects numeric inputs.

## Acceptance and boundaries

- Keep exact mathematical products as independent comparisons and match Excel rounding in the workbook. Four objects taken twice give 16. Two taken ten times give 1024. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Bound work by overflow, handle repeated ones in constant time and charge iterations to the workbook budget. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.

## Excel for Mac 16.118 correction

Main supplied a saved 288-row synthetic workbook with SHA-256 `839cc96bde60f6ed80bd148bbe4ef9b78147d25da6dad04e7ce4a63840f8fb99`. Its typed results take precedence over the new provisional boundary and single-rounding assumptions. Compare every native count exactly, including intermediate floating-point effects. Keep the independently calculated integer vectors and account explicitly for each difference. Check both a fresh calculation and a fresh XLSX import. Other Excel versions and untested inputs still require independent confirmation.
