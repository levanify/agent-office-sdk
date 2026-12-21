# FN-ISBETWEEN · ISBETWEEN · Information

[Registered operation and WORK-F1](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `ISBETWEEN(value_to_compare, lower_value, upper_value, [lower_value_is_inclusive], [upper_value_is_inclusive])` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Test whether a value lies between a lower and an upper bound. Both ends default to inclusive. Each optional flag independently controls whether equality at that end is allowed. An inverted interval never matches. See the [Google Sheets reference](https://support.google.com/docs/answer/10538337). This extension preserves its unprefixed spelling in XLSX. Warn in the picker that a compatible calculation engine is required on export. Native Excel evaluation is unverified.

Use workbook numeric coercion for the first three arguments and workbook truth coercion for the optional flags. Omitted flags remain inclusive. Propagate errors. Invalid arity or invalid text returns #VALUE!. Lift across arrays and ranges. Check native behavior for reversed limits, blanks and text separately.

## Acceptance and boundaries

- The interval from 1 through 2 includes 1 until the fourth argument is FALSE. A singleton interval includes its endpoint only if both flags are TRUE. Check every inclusion combination against enumerated values. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use two comparisons per output cell and constant extra space. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
