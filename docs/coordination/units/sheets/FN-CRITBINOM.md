# FN-CRITBINOM · CRITBINOM · Compatibility names

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `CRITBINOM(trials, probability_s, alpha)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Find the least integer k for which the probability of at most k successes in n independent trials with success probability p is at least alpha. Return zero when the first mass meets the threshold. Keep exact inclusivity when alpha equals a cumulative probability. Preserve the original spelling on export. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/critbinom-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Truncate nonnegative trials toward zero and require a safe integer count. Return zero for zero trials. Require both p and alpha strictly between zero and one as documented. Keep these endpoint conventions subject to native Excel comparison. Never round away the distinction between an exact threshold and the next representable rank.

## Acceptance and boundaries

- Four fair trials at alpha 0.3125 give 1. Raising alpha to 0.312500000000001 gives 2. Check independent integer outcomes, tails, ties and extreme counts. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use bounded storage and logarithmic search with charged comparisons. Preserve exact equality for small counts and use the smaller tail for large counts. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.

For fair trials through n = 1000, check the exact zero-count probability 2^−n and its neighboring binary inputs. At that threshold return zero. A rank one binary step above it requires at least one success. The probability immediately below gives zero. Include computed values at full binary precision in the comparison.
