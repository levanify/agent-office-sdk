# FN-CHISQ_INV_RT · CHISQ_INV_RT · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `CHISQ.INV.RT(probability, deg_freedom)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the nonnegative observation whose upper tail probability equals the supplied probability. Truncate the degrees of freedom and require 1 through 10^10. Return zero for probability one and reject probability zero. Reject probabilities outside [0,1] and unrepresentable large quantiles with #NUM!. Use the smaller probability for the search so tiny tails are preserved. Use _xlfn in exported formulas. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/chisq-inv-rt-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Neither the date system nor the current time affects numeric inputs.

## Acceptance and boundaries

- For two degrees of freedom the median is twice ln(2). Verify independent inverses of finite sums, endpoint handling and extreme tails. Confirm the provisional unbounded endpoint error with native Excel. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- When the supplied probability round trips through the 15-digit decimal input grid, preserve that exact decimal complement near one. For values between grid points computed by another formula, keep the binary complement. Compare both cases separately in native Excel.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use constant storage and a bounded monotonic search with a charge for every step and probability iteration. Pass explicit nonconvergence refusals through. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
