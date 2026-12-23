# Record dashboards

## RT-35, RT-36 and RT-37

A private dashboard combines a bar chart and summary metric over a grouped table. Support either widget alone and both in a chosen order. Use the same selected records and grouping pass for the grid, chart and metric. Use distinct ordered dimensions from recordGroup. Show counts and, for a selected duration measure, exact seconds and formatted elapsed time. Use null as a separate bucket from false, zero and empty text.

For a table object read, recordGrid.dashboard selects widgets and optionally an offset and limit for the chart. Return recordDashboard.widgets in the requested order. For bars return the total number of leaf groups, offset and the requested window of items. Each item has its typed dimension path, contributing count and optional elapsed total. For a metric return all matching records and total elapsed time irrespective of row and chart windows. Allow empty results with zero counts. Limit a chart window to 500 bars and default to 100. Use the returned file revision for the dashboard, grid rows and contributing record IDs. Bind continuation requests to the dashboard settings. To inspect contributors, use the typed path conditions with the view filter and follow record continuations.

Reject a chart request without grouping, invisible group inputs, repeated widgets, a window without a chart, a window beyond the last group and unsafe totals. Reject stale page continuations. A single filter affects every requested widget. Respect existing role checks and never modify the file to change the view. A reader can configure a private dashboard and change the view filter. Verify live updates, undo, data export and independent reopen, client parity, viewer permissions and browser isolation. Keep the existing local SDK dashboard grant tests.

## Focused verification

At 9cc9aac9 the grouped provider rejected the requested dashboard. At 7232121e, one summary and a page of bars use complete leaf-group counts and elapsed totals from the same query as the grid. The user can change the filter or hide and reorder the widgets without sharing that view. A change to an underlying duration and its undo updated both displayed widgets. The aggregate rejects a sum outside safe integer precision even when each group is valid.

The [dashboard](evidence/rt-35-7232121e-integration.json), [aggregate](evidence/rt-36-7232121e-integration.json) and [filter](evidence/rt-37-7232121e-integration.json) comparisons each have 29 matches per client. The clean focused run passed 30 tests across 14 files with 419 assertions. Engine, browser and server types, lint and formatting passed. Combined fetch contracts, shared evidence, performance, native and release gates remain open.
