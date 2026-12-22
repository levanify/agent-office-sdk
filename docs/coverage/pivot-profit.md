# SH-54 · Recalculate each pivot subtotal

Use the existing setPivot expression with a unique name, source fields in brackets, arithmetic and an explicit scope. For group scope, aggregate the referenced source columns in the current intersection before evaluating the formula. For row scope, evaluate each contributing row and aggregate the results. Rebuild row totals, column totals and the grand total from their own source rows. Never sum displayed ratios to obtain a grouped ratio. Compute subtotal order on the result.

Change formulas and scopes from the editor and the installed SDK, HTTP and MCP clients. Compare the whole matrix with an independent grouped calculation, inspect dependencies and reopen a saved report. Retain duplicates and reordered headings by field identity. Verify invalid formulas, self-reference, permission failures, retry, stale revisions, failed batch rollback, undo and redo. Distinguish editable session snapshots and baked Excel results from an editable native calculated measure.

## Focused verification

Revision `315b216f9f7eddcc99d77ebd3573c22b368fba52` passed all 24 focused cases. All 75 derived-measure observations and the 54 existing ranking and share observations matched. The original SH-51 client suite is byte-identical to the prior checkpoint. Both proof records, strict types, lint and formatting passed. The new comparisons passed on existing behavior.

Five sales across two teams and two quarters produced a grouped margin of 37/64, a sum of individual margins of 2.625 and an absolute profit of 37. The independent reference uses the source rows at each of nine intersections. Sorting by cost share reversed the teams. Duplicate contributors, renamed cost field, restart, retries and failed batch rollback retained the correct inputs. The numbers-only workbook passed package validation and reopened with the full profit matrix. Editable native calculated measures remain unimplemented. Excel verification, timing and combined checks remain open.
