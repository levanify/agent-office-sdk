# SL-33 • Linked table and chart refresh

L01, L04 and CMD-DECK-SET-TABLE-CELLS cover mapping a rectangular spreadsheet range into an existing slide table and refreshing it with a chart. Keep the chart and table editable. The source is a separately authorized spreadsheet.

Accept a `source` on `setTableCells` with `artifact`, a sheet-qualified A1 `range` and optional `sourceRevision`. Apply it instead of `content` to the named table cells, including `all`. Every source cell must map to exactly one destination with its own live field, using the current displayed value. Accept at most 500 linked cells, consistent with linked paste. Reject ambiguous content, dimension mismatches, merged destinations, unavailable cells and a stale or inconsistent source revision before changing the deck. An editor can select a table and choose to link the whole table from the existing spreadsheet dialog, explicitly seeing that the table contents will be replaced.

Create a slide table and chart fed from the same two-column model. Inspect the command schema and viewer refusal. Write the table through the dialog and through an agent. Change a spreadsheet number and refresh the two named objects in a single updateLinks edit. Check both values in the exported PPTX, unchanged shape order, atomic refusal when a named object is missing, and undo of the refresh without touching the source workbook. Keep existing unlinked table edits and single-cell linking available.

This unit covers manual group refresh and the range mapping prerequisite. Automated refresh, per-group results, native Office and other SL-33 evidence remain distinct.
