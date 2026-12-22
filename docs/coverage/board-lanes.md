# BO-03 and CMD-BOARD-RESIZE-LANE · Swimlanes

The [lane contract](../coordination/units/boards/BO-03.md) applies to each caller. A pool is an ordered, contiguous list of distinct sibling lanes sharing the cross-axis extent. Validate every supplied ID and the sequence before changing the selected divider. A missing lane outside the selected pair is still a missing object. A gap, repeated lane or different parent makes the pool invalid. Keep both affected lanes above the requested minimum and contain their direct members. Move descendants with their lane, retain local coordinates and reroute connected arrows. Restore the original bytes on undo.

## Delivery

Keep the existing five-command Board provider by default. A host can explicitly request layout edits. The deployed host must opt in to Boards and announce resizeLane to make it available. An unannounced divider must be absent from discovery and refused on a direct edit. Worker reads and reopened files agree with the authorized editor after a resize. Check editor, viewer and foreign tenant rights with synthetic fixtures. On each installed client, HTTP and MCP, compare discovery, refusals, retry, stale edits, geometry, restart and undo.

## Editor

For an authorized editor selecting a lane with an adjacent sibling, offer the shared divider, first lane size and common minimum. Show only matching siblings. Use the selected frame as the first lane. The orientation follows the edge. A single apply sends one resize at the revision where the person began editing. A concurrent change must not apply a prepared size to new geometry. Exclude viewers, locked lanes, locked pools and unannounced operations. Check a rendered member and the stored parent-relative position through undo and redo. Keep native interchange and timed checks distinct.

## Arrows across lane boundaries

A card inside a containing lane can connect to a card in another lane. The connector may pass through its own source and destination containers, including nested ancestors. Unrelated objects remain obstacles even if their bounds enclose a port. Verify endpoint positions after a divider resize and restore, plus a negative control where a different object covers the source. The first independent file trial on `98aaff99` refused the unblocked path before the divider moved. Preserve that case.
