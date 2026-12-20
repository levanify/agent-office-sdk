# FN-FINV · FINV · Compatibility names

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `FINV(probability, deg_freedom1, deg_freedom2)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Find the nonnegative variance ratio with upper F probability equal to the requested rank. Keep the compatibility spelling intact on export. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/finv-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Require probability in [0,1]. Truncate degrees toward zero and require positive safe integer results. For the upper inverse require both degrees below 10^10 pending separate native boundary comparison. Return zero at one and #NUM! at the unbounded opposite endpoint. Preserve the 15-place decimal complement convention near one, and the binary complement for ranks between the grid points. Confirm degree limits, endpoint errors and computed near-one ranks against native Excel.

## Acceptance and boundaries

- Two degrees on each side at probability 0.25 gives 3. Test unequal degrees, exact reciprocal relationships and small tail ranks against independent polynomial references. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use bounded log-odds inversion of the beta distribution and constant storage. Charge each bisection and continued fraction iteration. Keep tiny tail ratios in log space until applying the ratio of degrees. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
