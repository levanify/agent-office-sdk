# FN-FORECAST_LINEAR · FORECAST_LINEAR · statistics

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `FORECAST.LINEAR(x, known_ys, known_xs)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Predict y at the given observation using least squares. Constant x gives #DIV/0!. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/forecast-linear-function).

Match inputs by position in row order. Different lengths give #N/A. Include numeric pairs including zero and ignore positions containing a blank, logical or text value. Propagate cell errors and reject invalid arity with #VALUE!. Preserve the original units after centering and scaling. Return #NUM! on unrepresentable results. Correctly handle both large offsets and small scales.

## Acceptance and boundaries

- For x = (−1E200,0,1E200) and y = (−1,1,3), predict 2 at 5E199. Preserve the existing native examples and add a focused regression for precision at large offsets or extreme scales. Native comparisons stay separate.
- The line through (0,−1E308) and (5E307,0) gives 1E308 at 1E308. At 1.5E308 its prediction overflows. Preserve representable results even if an unscaled intermediate product overflows.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use linear work and storage in the included observations. Preserve sparse traversal and calculation budget handling. Keep all state local to the calculation. Depend on the typed function registry, editor help, numeric pair selection, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
