# SL-34 • Live spreadsheet on a slide

A person can select a slide table mapped to one rectangular source and open its spreadsheet editor in the slide area. The slide stays active. Use the existing table position and dimensions as the display frame, and the saved cell links as the sheet ID and source range. Enter live mode explicitly. Show where the numbers come from and start at the mapped source. Unlinked tables, ambiguous sources and incomplete rectangles do not offer the whole-sheet action.

Use the real spreadsheet editor and its own authorized file connection, calculation, selection, save state and undo stack. Keep a workbook tab available for unsaved work. Neither viewing nor changing the workbook writes a deck revision. Only an explicit slide update may copy current results to the deck. Bind the update to the saved source revision. Leave the workbook unchanged when undoing the slide update. A workbook undo has no effect on the last saved slide. Refuse access to a private model even for an editor of the deck. Do not show the model title or live editor on denial.

Build a two-column linked slide table showing an input and a calculated result. Change the input inside the slide and observe recalculation, then update the slide, reopen the exported PPTX and compare both histories. Exercise the independent undo paths and check a second person without workbook access. This unit covers the workspace mount and explicit refresh of a pre-existing linked table. Creation from the agent, other host surfaces and native Office trials need separate evidence.

## Mounted workbook comparison

At `3a4539af` the linked table had no live-sheet action for [the owner](evidence/sl-34-3a4539af-mounted-red.json) or [a second editor](evidence/sl-34-3a4539af-access-red.json). In the first implementation a static click wrote a Move revision because adding the action shifted the slide between pointer events. The action now floats above the canvas. The unchanged history assertions cover the regression.

At `4e815a22` both [browser cases](../../packages/checks/src/beside-chat/live-slide-sheet.test.ts) passed. The authorized worksheet opened at D4 and kept the deck active. Editing E4 from 17 to 26 changed E5 from 34 to 52 with no deck revision. Updating the slide table added one deck revision. Workbook undo restored 17 and 34, leaving 26 and 52 in the PPTX. Slide undo restored the original slide without changing the workbook revision. A slide editor lacking spreadsheet access saw an access refusal, no source title and no grid. Neither history changed.

The ten focused workspace and link suites passed 59 cases and 278 assertions, including the board provider, chat entry and workspace connection controls. Strict engine, browser and server types, scoped lint and formatting passed. The live mount uses the workspace provider, opens a separate workbook tab and expands the active table into a full worksheet in the slide area. The authorization check covers initial denial. Revocation mid-edit, native Office behavior and release qualification remain open.

## SL-34 and CMD-DECK-ADD-TABLE • Create the linked frame in one edit

Use `addTable` with `slide`, `position` in points, and `source` containing the spreadsheet `artifact`, sheet-qualified A1 `range` and optional `sourceRevision`. The same source fields apply to existing tables. A source-backed table opens in live mode on request. Infer the exact table dimensions from the range. Allow matching explicit dimensions, styling and column widths. Reject reversed, empty, oversized and mismatched ranges, source plus content, inaccessible cells and missing or stale results before creating the shape. Keep the limit of 500 linked cells and the table limit of 75 columns.

Use an agent to discover and create a table from a formula-bearing worksheet through HTTP and MCP. Check the saved bounds, live links and reopened PPTX values, the source trace under the caller's permissions, an idempotent retry and undo of the frame without changing the spreadsheet. A slide editor cannot use the command to read a private workbook. Leave existing unlinked and individual-cell workflows intact.

### Creation comparison

At `fa9d9ffd` the operation [did not accept a source](evidence/sl-34-fa9d9ffd-create-red.json), [could not check a stale revision](evidence/sl-34-fa9d9ffd-reject-red.json), [omitted source discovery](evidence/sl-34-fa9d9ffd-agent-red.json) and [failed before testing the private source](evidence/sl-34-fa9d9ffd-access-red.json).

At `35b7b58e`, the [deck cases](../../packages/checks/src/decks/live-table-creation.test.ts) reopened a 200 by 100 point table at 20 by 40 points and checked the live mapping from a quoted Z7 to AA8 range. Mismatched dimensions, oversized and reversed ranges, conflicting content and stale revisions left the package unchanged. The [server cases](../../packages/checks/src/server/live-table-creation.test.ts) verified command discovery and a four-cell frame showing 16 and the formula result 48. The source trace resolved to the model. Replaying through the other transport returned the same change. Undo removed the frame and its links without changing the model. A second editor could not import private values.

The 14 focused suites passed 134 cases with 1,065 assertions. All three strict type checks, scoped lint and formatting passed. The runs exercise HTTP, MCP, internal PowerPoint package reopening and previous browser controls. They do not qualify a native Office result, dedicated installed SDK tests or a release.

## SL-34 • Insert from a slide without an existing table

In the spreadsheet link dialog offer a new live sheet on a blank slide. Pick the spreadsheet and a sheet-qualified rectangle. Preview the source revision and sample values under the current user's access. Keep insertion unavailable until the preview matches the current file and range. Changing the range or file invalidates the preview. Reject invalid bounds before reading. Center the linked table in the slide and pass the reviewed revision to `addTable`. A source change between preview and insertion must leave the slide empty and explain the stale review.

Exercise the actual browser dialog with a formula range, change the range after preview, change the source from another session, and inspect the slide after the stale request and after a successful retry. Open the created live sheet, verify the worksheet selection, and return to the slide. Preserve the legacy number, column chart and existing table choices.

### Preview comparison

At `27fc3b53` the [dialog choices](evidence/sl-34-27fc3b53-insert-red.json) were a number or column chart, scatter or bubble. At `700d771c` the [same browser case](../../packages/checks/src/beside-chat/insert-live-sheet.test.ts) saw New live sheet, blocked an oversized range and previewed 24 at the reviewed revision. Changing the range cleared the preview. A concurrent workbook edit caused a stale refusal and no change to the slide revision. A new preview showed 54. Inserting added exactly one revision containing a table with 27 and 54. Its live editor opened at D4.

The 10 focused suites passed 20 cases with 399 assertions. All three strict type checks, scoped lint and formatting passed. The preview requires a complete source rectangle and shows up to five rows and columns. The full range is linked. Native Office and release checks remain outstanding.
