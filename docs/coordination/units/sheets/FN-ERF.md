# FN-ERF · ERF · Engineering

[Registered operation and SH-43](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `ERF(lower_limit, [upper_limit])` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Compute the error function from zero to the input. Keep tiny positive and negative values distinct from zero. When given two limits, integrate from the first limit to the second. Respect the sign for reversed limits. Use the direct tail for large inputs and avoid subtractive cancellation on narrow intervals. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/erf-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Neither the date system nor the current time affects numeric inputs.

## Acceptance and boundaries

- At zero return 0 and at 1 return approximately 0.842700792949715. Check both signs across every rational approximation region. Verify tiny nonzero references by relative error. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use bounded scalar work and constant extra storage. Preserve the existing normal distribution and deterministic exponential paths. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
