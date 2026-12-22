# SH-52 · One selection for related summaries and a chart

Use the existing `setPivot` command. Link a second report on the same table or bounded range with `filtersFrom` and point its `chart` at an editable chart. Set `filter.field` and `filter.members` on the controlling pivot. Clear with `filter: null`. Inspect each report, its drill rows and the chart body after a change, clearing the selection, undo, redo and restart. A linked chart must use the filtered body without grand totals or residual categories. Unlinking must leave the report independent.

Verify that editor controls can create and inspect the relationship. Through the installed SDK, HTTP and MCP, test discovery, roles, cross-organization isolation, retries, stale proposals, concurrent edits and refusal before partial writes when an output cannot expand. Direct workbook checks must distinguish preservation in a session snapshot from an editable Excel export. Record the unsupported dynamic workbook features separately from external Excel checks.

## Focused verification

Revision `c995efff5a745d1b795370c8fc4f189bf8336fcb` passed 22 cases across shared-slicer, slicer-clients, slicer-copy, pivot-session and linked-pivot-sums. All 81 observations agreed across the installed action client, HTTP and MCP. Strict types, lint, formatting and the SH-52 proof check passed. A missing Table announcement and a second click on an already open panel caused the two early browser timeouts. Correcting test navigation exposed no product failure.

Selecting Open yielded two contributions and a total of 13. The chart showed West at 8 and 5 without East or grand totals. Clearing brought back all four sales, both categories and the total of 29. The editor, API and saved session kept the link, including after undo and redo. Detaching preserved a separate report. An occupied expansion, cycle, conflicting chart, unauthorized edit and stale exact proposal made no partial changes.

A numbers-only workbook passed the package check and reopened with the selected results and no dynamic pivot or slicer parts. Editable native Excel shared filters and pivot charts remain unimplemented. The default export refuses this unsupported combination. Separate Excel interoperability, performance and integrated release checks remain open.
