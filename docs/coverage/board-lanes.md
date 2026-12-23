# BO-03 and CMD-BOARD-RESIZE-LANE · Swimlanes

The [lane contract](../coordination/units/boards/BO-03.md) applies to each caller. A pool is an ordered, contiguous list of distinct sibling lanes sharing the cross-axis extent. Validate every supplied ID and the sequence before changing the selected divider. A missing lane outside the selected pair is still a missing object. A gap, repeated lane or different parent makes the pool invalid. Keep both affected lanes above the requested minimum and contain their direct members. Move descendants with their lane, retain local coordinates and reroute connected arrows. Restore the original bytes on undo.

## Delivery

Keep the existing five-command Board provider by default. A host can explicitly request layout edits. The deployed host must opt in to Boards and announce resizeLane to make it available. An unannounced divider must be absent from discovery and refused on a direct edit. Worker reads and reopened files agree with the authorized editor after a resize. Check editor, viewer and foreign tenant rights with synthetic fixtures. On each installed client, HTTP and MCP, compare discovery, refusals, retry, stale edits, geometry, restart and undo.

## Editor

For an authorized editor selecting a lane with an adjacent sibling, offer the shared divider, first lane size and common minimum. Show only matching siblings. Use the selected frame as the first lane. The orientation follows the edge. A single apply sends one resize at the revision where the person began editing. A concurrent change must not apply a prepared size to new geometry. Exclude viewers, locked lanes, locked pools and unannounced operations. Check a rendered member and the stored parent-relative position through undo and redo. Keep native interchange and timed checks distinct.

## Arrows across lane boundaries

A card inside a containing lane can connect to a card in another lane. The connector may pass through its own source and destination containers, including nested ancestors. Unrelated objects remain obstacles even if their bounds enclose a port. Verify endpoint positions after a divider resize and restore, plus a negative control where a different object covers the source. The first independent file trial on `98aaff99` refused the unblocked path before the divider moved. Preserve that case.

## Focused validation

At `88a20648e9749dad98bea3a9e1439ba4c8910ff1` the engine accepted two invalid pools and a host announcing the new command could not start. The negative control already refused the unannounced operation. At `4fa6f1e16e71fd4c62e0076e6bfa2148c51caaa0` the editor registration check independently observed no role for the divider. The fix in `ee3283d5` validates the complete ordered pool, adds an explicit layout option to the provider and offers editors an adjacent divider with a captured revision.

The connected-card fixture at `98aaff99326276bf14c714f407dc25e7f8a2ecef` revealed a separate route failure. At `9c34caa9b910c438132fdf9c1abdbca9c23765d0` the router treated a card’s own container as a blocking rectangle. The correction in `66bccdde403adf2ad6eed07557403cad4afa131b` permits the endpoints’ containing lanes and retains the obstruction test for unrelated shapes.

That revision passed 192 focused cases across 54 files, all three strict type projects, changed-file lint and formatting. The [36 lane observations](evidence/bo-03-66bccdde-integration.json) include an installed SDK, HTTP and MCP with a production worker restart. [BO-01](evidence/bo-01-66bccdde-integration.json) and [BO-02](evidence/bo-02-66bccdde-integration.json) matched all 210 earlier observations. The browser exercised horizontal resizing and a stale form. The three clients exercised vertical resizing. A separate Board snapshot verified connector endpoints on reopen, undo and redo. The hosted frame provider still excludes connector authoring. No rollout announcement changed. BO-03 and its command still need independent native and measured performance checks. Repeat BO-01 native and timing comparisons on the final integrated sources, including the provider, worker, startup and router edits from this unit.
