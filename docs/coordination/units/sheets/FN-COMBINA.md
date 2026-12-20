# FN-COMBINA · COMBINA · Math

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `COMBINA(number, number_chosen)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Count unordered selections of k items from n with repetition using C(n+k−1,k). See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/combina-function).

Allow repetition even for k > n when n is positive. COMBINA(2,4.7) is 5. When both arguments truncate to zero, the result is 1, including (−0.5,−0.8). Otherwise a negative argument or zero supply is invalid. Truncate fractional counts toward zero.

Use workbook number coercion for numeric text, logical values and empty cells. Pass through cell errors. Return #VALUE! for invalid arity or unconvertible text and #NUM! for domain errors or overflow. Lift scalar calculations across array and range inputs using the existing broadcast rules. Neither the date system nor the current time affects numeric inputs.

## Acceptance and boundaries

- Choosing three from four gives 20. Check large coefficients against independently computed integers and reject overflow without evaluating factorials. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Charge each coefficient step. Use the smaller symmetric index and stop on overflow, bounding work even on enormous inputs. Keep all state local to the calculation. Depend on the typed function registry, editor help, scalar coercion, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.

## Excel for Mac 16.118 correction

Main supplied a saved 288-row synthetic workbook with SHA-256 `839cc96bde60f6ed80bd148bbe4ef9b78147d25da6dad04e7ce4a63840f8fb99`. Its typed results take precedence over the new provisional boundary and single-rounding assumptions. Compare every native count exactly, including intermediate floating-point effects. Keep the independently calculated integer vectors and account explicitly for each difference. Check both a fresh calculation and a fresh XLSX import. Other Excel versions and untested inputs still require independent confirmation.
