# FN-TINV · TINV · Compatibility names

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `TINV(probability, deg_freedom)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the nonnegative t variate whose two tails together equal the requested probability. Preserve the compatibility spelling on export. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/tinv-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Truncate degrees toward zero and require a positive safe integer. Require 0 < probability ≤ 1. Return zero at probability one. Keep the near-one decimal complement policy for ranks on the 15-place grid and binary complements elsewhere. Confirm degree limits and endpoint behavior with native Excel.

## Acceptance and boundaries

- At one degree of freedom the rank 0.5 gives 1. Verify tail symmetry and independent polynomial and trigonometric references. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use constant storage and a bounded log-odds search. Charge each bisection and beta evaluation. Preserve tiny tail probabilities and avoid intermediate overflow. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
