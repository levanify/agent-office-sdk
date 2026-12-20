# FN-BINOM_DIST_RANGE · BINOM_DIST_RANGE · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `BINOM.DIST.RANGE(trials, probability_s, number_s, [number_s2])` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Calculate the probability of a count of successes in independent trials with the same probability of success. Return the inclusive probability from number_s to number_s2. With the upper argument omitted, return the mass at number_s. Export using _xlfn. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/binom-dist-range-function).

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Truncate nonnegative counts toward zero. Require probabilities in [0,1], count bounds in increasing order within the trial count, and trial counts in the safe integer range. Zero trials always have zero successes. At probability zero or one, place all mass at the corresponding endpoint. Preserve a small probability directly and use the decimal complement convention for near-one inputs. Evaluate narrow intervals without subtracting two probabilities rounded to one. Verify fractional boundaries and exceptional inputs against native workbooks. See the [beta and binomial relationship](https://dlmf.nist.gov/8.17#E5).

## Acceptance and boundaries

- Out of four fair trials, two successes have mass 6/16. The interval from one through three gives 14/16. Test exact rational references at small counts and concentrated large samples. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use constant storage, bounded probability evaluations, and log scaling. Avoid computing factorials or enumerating an unbounded number of trials. Charge each continued fraction iteration. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
