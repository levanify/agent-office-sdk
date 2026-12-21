# FN-ROUNDBANK · ROUNDBANK · Math

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `ROUNDBANK(number, num_digits)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Round a number to a signed count of decimal places. For an exact tie choose the nearest even multiple. Apply the workbook precision policy to the scaled magnitude. Restore the sign after rounding. See the [WPS reference](https://www.wps.ai/en-us/docs/wps-sheets/formulas-and-functions/roundbank/windows/introduction/). This is an extension. Preserve the unprefixed formula through XLSX re-import, and warn in the picker that export needs a compatible calculation engine. Desktop Excel evaluation is unverified.

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Require both arguments. Truncate the digit count toward zero. Return #VALUE! for invalid arity or unconvertible text and #NUM! on output overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Neither the date system nor the current time affects numeric inputs.

## Acceptance and boundaries

- ROUNDBANK(2.5,0) is 2, ROUNDBANK(3.5,0) is 4 and ROUNDBANK(-25,-1) is −20. Check both sides of ties with independent Decimal quantization. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Reuse ordinary workbook rounding at constant cost. No iterative decimal scaling. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
