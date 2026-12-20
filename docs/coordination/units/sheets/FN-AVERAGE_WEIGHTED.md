# FN-AVERAGE_WEIGHTED · AVERAGE_WEIGHTED · Statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `AVERAGE.WEIGHTED(values, weights, [additional_values, additional_weights], …)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Compute the sum of each matched value times its weight divided by the sum of all weights. Accept one or more consecutive pairs of scalars or same-shaped arrays. Include zero values. Exclude zero weights. See the [Google Sheets reference](https://support.google.com/docs/answer/9084098). Classify this separately from Excel functions. Preserve the dotted spelling and warn users in the editor that export requires a compatible engine. Native evaluation by Excel is unverified.

Require both members of each pair and matching row and column counts. Reject missing arguments with #VALUE! and mismatched shapes with #N/A. Propagate errors. Skip positions with blanks, text or logical entries. A negative weight in a numeric pair returns #NUM! and no positive weight returns #DIV/0!. These error codes and nonnumeric conventions need separate compatibility checks.

## Acceptance and boundaries

- Values 2 and 4 with weights 1 and 3 average to 3.5. Verify mixed ranges and scalars against exact rational references, large and tiny products, interval endpoints and cancellation. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Traverse populated positions once per pair. Bound arithmetic storage by the binary64 exponent range and input count. Prevent overflow and underflow of intermediate products and loss of small terms through cancellation. Keep all state local to the calculation. Depend on the typed function registry, editor help, pair traversal, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
