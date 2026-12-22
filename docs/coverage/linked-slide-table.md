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

## SL-33 • Automatically update a mounted table while its workbook is open

Keep manual refresh as the default. In the live sheet let a deck editor explicitly turn on automatic updates for the selected table in this session. Explain when automatic updates stop. Start from a saved, reviewed table and workbook. Follow the workbook's committed changes, coalesce successive revisions and recheck the selected table's linked sources under current access before updating. Leave unrelated changes alone. Apply compatible updates through one named, revision-guarded `updateLinks` edit. Never write the spreadsheet during refresh. Preserve unrelated slide changes and keep model and deck histories separate.

Let the user pause, including by leaving the live sheet. An undo of the refresh pauses automation and must not be overwritten by a later workbook edit. Also pause on a change of binding, a disconnected or inaccessible source or a refused update. Requiring the user to enable the feature again after review avoids applying a stale selection.

Check in a browser using independent edits to the model. Compare the deck revision before opting in, after an unrelated source change, after an input change updates its formula, and after undo. Check the model revision after the refresh and after undo. This is a live-session policy. Persistent automation on closed files and multi-object subscriptions require separate work.

### Mounted table comparison

At `450e22a9` the browser found no automatic refresh control in the [normal](evidence/sl-33-450e22a9-follow-red.json) and [revoked access](evidence/sl-33-450e22a9-revoked-red.json) cases. At `c2dc458a` the [same browser tests](../../packages/checks/src/beside-chat/automatic-slide-table.test.ts) verified no initial automation, no deck revision after an unrelated F9 change, and one revision moving the slide from 12 and 24 to 31 and 62 after a source input changed. Slide undo restored 12 and 24, paused the subscription and left the new workbook values intact. Revoking workbook access removed the grid. Later changes did not reach that slide. The additional [manual pause case](../../packages/checks/src/beside-chat/slide-table-updates.test.ts) verified two successive updates to 11 and 12 and no change after pausing and setting the source to 13.

The 12 focused suites passed 33 cases and 247 assertions. All three strict type checks, scoped lint and formatting passed. Burst coalescing is implemented but not timed independently. This evidence applies only while the user has the live sheet open in the workspace. Multi-object and closed-file refresh, a separate revert action, native Office and release checks remain open.

## SL-33 • Revert the latest refresh of one live table

Within a workspace session offer Revert table update only to an authorized editor and only for their last saved, single-table refresh of the current binding. Identify the saved change by its own history entry, table anchor, source revision, source file and linked field IDs. A different editor's intervening refresh or a replaced binding makes the control unavailable. Do not offer a partial revert of a multi-target edit. Recheck eligibility at execution. A repeated invocation of the same control must not consume another history step.

Use the regular authorized undo request on that exact change. Pause active automatic updates before reverting. Restore prior displayed values and link revisions and preserve later independent slide changes such as speaker notes. Leave the workbook at its latest revision. The usual redo path can reapply the refresh. If the server refuses, use the existing conflict and retry path.

Test a manual update, subsequent speaker notes from the same editor, revert and redo in the browser. Verify the live table and notes in the exported PPTX, independent model revision and lack of an eligible revert after another person refreshes. Cover an older queued click and retry of the exact change independently.

### Scoped revert comparison

At `44809ae3`, the [browser found zero eligible controls](evidence/sl-33-44809ae3-revert-red.json) after a reviewed update and a separate note edit. At `fdea4c66`, the [same case](../../packages/checks/src/beside-chat/revert-slide-refresh.test.ts) reopened the PPTX after reverting 23 and 69 to 16 and 48 and checked the later notes, previous link revisions and unchanged workbook. Redo restored 23 and 69. A competing refresh to 35 and 105 removed the former editor's revert control. The first implementation kept a stale control after the competing revision. Eligibility now comes from the current file snapshot and is checked again on activation.

The viewer had no update, automatic refresh or revert option. [Session cases](../../packages/react/src/connection/scoped-undo.test.ts) confirmed that double activation, a stale control after redo and a temporary disconnect never redirected undo to the later notes. The 22 focused suites passed 92 cases and 392 assertions. All three strict type checks, scoped lint and formatting passed. This evidence covers a saved, single-table refresh in the active session. Multi-object selection, persisted policies, native Office, SDK integration and full release qualification remain open.

## SL-33 • Review a selection of linked objects in Decks

In the Links panel, let editors select consuming objects by slide and name. Show source, status and field count per object. Keep all linked fields of one table, chart or text shape together. Selecting one object with several ranges must not update just one series or cell. Keep the existing single-number controls and the ability to update all.

Before applying, show a review of the selected objects against the current authorized spreadsheet revisions. Include changed source ranges, previous displayed values when available, and the latest trace summaries. Read through linked trace pages. Reject the review if the deck changed, a required link or file cannot be checked, or a spreadsheet changed while the review was read. Never offer a partial group. A new selection or a changed deck invalidates the proposal. A viewer cannot apply a refresh.

Apply the reviewed revisions with one named updateLinks change. If the workbook changed after the review, refuse the group and allow a fresh review. Check a multi-source table and chart in the browser with a separate unselected object. Verify one saved revision, the actual PPTX chart values, table values and source revisions, and one undo restoring both. Check that an inaccessible source exposes neither its title nor newer values.

### Selected object comparison

The first browser run at `57c7e5cc` found zero selection panels for an owner. Its private chart setup did not return a saved revision, so it supplied no access evidence. The revised fixture linked the chart before access was restricted and checked the denial independently. At `f35d96df`, the owner and the [editor with revoked access](evidence/sl-33-f35d96df-revoked-red.json) both found zero selection panels.

At `8a9847e7`, the [same three browser cases](../../packages/checks/src/beside-chat/review-linked-objects.test.ts) verified a two-source proposal. Removing a selection invalidated it. Changing the chart source from 573 to 632 after review left the deck untouched. Reviewing again and applying once changed the table from 17 to 41 and the chart from 22 to 632 in the reopened PPTX. The unselected table kept 17 and its earlier revisions. One undo restored both selected objects. The restricted source gave no proposal, workbook title or new value to the editor. A viewer had neither review nor update controls.

The 11 focused suites passed 19 cases and 267 assertions. Strict engine, browser and server types, scoped lint and formatting passed. This covers manual group review and standard undo. The trace provides range summaries. Persistent automatic groups, independent multi-object revert, native Office and release checks still require their own evidence.

### SL-33 and SL-34 • Installed client comparison

The [installed-client scenario](../../packages/checks/src/server/installed-slide-links.test.ts) at `7d1d6e72` used an offline package of the core SDK. It discovered addTable, setTableCells and updateLinks for an editor and checked that discovery denied a viewer. One request and its retry created a formula-fed table and chart together. Changing the input in the spreadsheet moved the formula result from 21 to 42. The trace identified both affected links. A stale remap and a stale update were refused without changing the exported PPTX.

The fresh update and its retry produced one new revision. Both objects read 42 after reopening. Undo restored 21 and all five earlier link revisions, leaving the workbook at its newer revision. A subsequent table-only remap kept the chart at 21. One case with 32 assertions, server strict types, scoped lint, formatting and isolated host cleanup passed. This is SDK evidence for the linked edit operations. The interactive sheet itself still depends on a mounted, authorized editor session. Desktop Office and release checks remain open.
