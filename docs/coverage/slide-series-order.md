# SL-32 • Moving a series within a combination chart

H04 and D12 cover moving a series without changing the chart's position or its data associations. CMD-DECK-MOVE-SERIES resolves a name or a one-based position among visible series. A numeric destination counts only movable series within the same plot group. Keep this rule and the stacked-area reversal. Also accept `earlier` and `later` for a single step inside that group. The agent should not need to count columns to move a line.

In the Series panel, Move before and Move after must follow that same rule and keep the selected series. Disable the direction that would cross a group boundary. A relative request beyond a boundary is invalid. Derived series remain fixed. Refusals leave the file unchanged. Preserve the existing restrictions on unknown content, editing rights and concurrent writes.

Start with two columns and two lines on a secondary axis. Move the last line earlier, then change its values in the reordered data. Confirm the order, values and stable series identifiers after writing and reading PPTX. Confirm the same graphic frame, transform and chart relationship after both changes and after undoing each one. A concurrent reorder of the same group must conflict. Test a valid movement in the other direction too.

Use a focused editor check and a separate command check. A saved PPTX comparison here is internal. Retain the native PowerPoint and broader SL-32 release requirements.

## Focused comparison

At `0cd91bee` the editor selected Plan after a request to move Actual before it. Both relative moves were refused. See the [panel](evidence/sl-32-0cd91bee-panel-red.json), [placement](evidence/sl-32-0cd91bee-placement-red.json) and [boundary](evidence/sl-32-0cd91bee-boundary-red.json) comparisons.

At `6c2ec485` all 39 cases in the eight focused files passed. The browser kept Actual selected, changed its first value to 17 and saved the reordered series. MCP moved the line earlier and HTTP moved it later. A separate [PPTX comparison](../../packages/checks/src/charts/slide-series-order.test.ts) checked both undos, frame and chart relationship, values, series IDs, replay and conflict. All 222 cases in the 21 other files bound to the affected chart claims passed. Engine, browser and server type checks, lint and formatting passed. No native Office trial or release qualification was run.
