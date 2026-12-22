# SL-33 • Linked table and chart refresh

L01, L04 and CMD-DECK-SET-TABLE-CELLS cover mapping a rectangular spreadsheet range into an existing slide table and refreshing it with a chart. Keep the chart and table editable. The source is a separately authorized spreadsheet.

Accept a `source` on `setTableCells` with `artifact`, a sheet-qualified A1 `range` and optional `sourceRevision`. Apply it instead of `content` to the named table cells, including `all`. Every source cell must map to exactly one destination with its own live field, using the current displayed value. Accept at most 500 linked cells, consistent with linked paste. Reject ambiguous content, dimension mismatches, merged destinations, unavailable cells and a stale or inconsistent source revision before changing the deck. An editor can select a table and choose to link the whole table from the existing spreadsheet dialog, explicitly seeing that the table contents will be replaced.

Create a slide table and chart fed from the same two-column model. Inspect the command schema and viewer refusal. Write the table through the dialog and through an agent. Change a spreadsheet number and refresh the two named objects in a single updateLinks edit. Check both values in the exported PPTX, unchanged shape order, atomic refusal when a named object is missing, and undo of the refresh without touching the source workbook. Keep existing unlinked table edits and single-cell linking available.

This unit covers manual group refresh and the range mapping prerequisite. Automated refresh, per-group results, native Office and other SL-33 evidence remain distinct.

## Focused comparison

At `e88b64b3` a table [mapping](evidence/sl-33-e88b64b3-mapping-red.json) produced no recorded edits and a mismatched range [failed](evidence/sl-33-e88b64b3-refusal-red.json) because source was unknown. The [agent discovery comparison](evidence/sl-33-e88b64b3-refresh-red.json) retains the two missing schema keys. The first browser probe read an empty picker. At `194e71b4` the [visible picker](evidence/sl-33-194e71b4-panel-red.json) offered the three chart choices and no whole-table action.

At `d088921b` a local browser mapped the spreadsheet onto the selected table, preserved that one shape and refreshed a changed value from 23 to 93. HTTP and MCP exposed the source input, rejected a viewer and stale source, refreshed a table and chart from 45 to 82 and undid both while the spreadsheet stayed at 82. Reopened PPTX values and shape names were checked. A separate [access case](../../packages/checks/src/server/table-source-access.test.ts) confirmed that a deck editor without source access could not disclose or write the spreadsheet values. All 121 focused cases in 17 files passed, including the TC15 and table controls. The three type checks, scoped lint and format checks passed. Native PowerPoint remains unverified.

## SL-33 and CMD-DECK-UPDATE-LINKS • Refresh at the previewed revisions

An agent names the chart, table, linked text or individual links in `links`. For a reviewed group, pass `sourceRevisions` as an array of objects with `artifact` and `revision`, one for every source and no others. Only explicit groups may require revisions. Keep the existing best-effort behavior of unguarded `all`. Use the normal destination base revision.

Read sources under the caller's current permissions. Do not fetch extra sources from the revision list. Refuse the entire reviewed group if a source is missing or unavailable, if any revision differs, or if the list is incomplete, duplicated or contains unused entries. Never expose an unavailable source revision. Commit matching changes together, including the new revision on unchanged members. A retry using the same change ID must give the same answer even if a source has since changed. Undo restores the previous deck values and source bindings while leaving independent spreadsheet revisions in place.

Check a table and chart fed from two spreadsheets through the HTTP and MCP edit endpoints. Change both inputs, let one advance past preview, then compare the rejected result with the last saved slide. After a new preview verify both values, unchanged cells' revision, retry and undo. Separately compare two guesses of a private spreadsheet revision from a deck editor without spreadsheet access.

### Reviewed source comparison

At `0eb94163`, both [the stale revision](evidence/sl-33-0eb94163-refresh-red.json) and [the inaccessible source](evidence/sl-33-0eb94163-access-red.json) failed because the input was unknown. At `37f99d51`, the [same cases](../../packages/checks/src/server/reviewed-slide-refresh.test.ts) confirmed the stale and invalid groups left 17 and 22 in the PPTX. A matching review stored 41 and 47 with all four table cells at the same new revision. Replaying the MCP edit over HTTP after a later workbook edit returned the original change. Undo restored the original slide values and bindings and left the new workbook revision intact. Both guesses for an inaccessible spreadsheet gave the same refusal without its title or a revision comparison.

The 18 focused suites passed 616 cases with 2,651 assertions, including the affected document and spreadsheet link controls. Strict engine, browser and server types, scoped lint and formatting passed. This covers a manual named refresh. Automatic refresh, independent group revert, native Office trials, dedicated SDK cases and release checks remain open.
