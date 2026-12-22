# Calendar and timeline for records

## RT-21 and RT-27

Use two distinct visible date columns in an unfiltered table. Select an inclusive range of up to 366 days. Include every intersecting span, skip two empty dates and reject a single missing date or a reversed span. Order by start date and stable record ID. Pack overlaps in separate lanes, reusing a lane on the next free day. Return the full stored start and end alongside the clipped offset and day count. Compute lanes before paging and keep dates independent of task dependencies.

In the browser, allow private calendar and timeline views with a choice of date fields and range. Dragging an item to a local day moves its entire span. Offer an alternate move from a UTC instant in a named time zone. Interpret each instant with the rules for that day at the selected location, including daylight changes. Never derive civil dates from the server or browser default zone. Show the resulting dates before committing an alternate move. Preserve the original number of calendar days. A viewer can inspect records and change the view. Only an editor with field edit access can move an item.

For a table object read, use recordGrid.schedule with the mode, start and end field IDs, from and through dates and a timezone. Return recordSchedule with the total intersecting records, number of lanes, range length in days, visible entries on the current page and projected records in that order. A move request names a visible record and either a day or a UTC instant. It returns the two proposed setField changes without writing. An unchanged date returns an empty list. Submit changes together with exactRevision, the revision, request and seen data from that read. A stale edit or cursor must be refused. Keep the existing SDK grants and operation grants.

Verify an actual month boundary drag, daylight changes, clipped overlaps, page stability, private viewer updates, malformed inputs and access refusals. Exercise retry, undo, redo, export and independent reopen via installed SDK, HTTP and MCP.

## Focused verification

The [initial assertion](evidence/rt-21-898003c8-red.json) recorded the unsupported schedule at 898003c8. Product revision 2ec69819 passed 35 tests in 18 files with 570 assertions. A browser editor moved a three-day item from February into March. An independent viewer saw the timeline update, undo and redo. A pending UTC move was refused after another edit, then the editor submitted a fresh move. The [calendar](evidence/rt-21-2ec69819-integration.json) and [timeline](evidence/rt-27-2ec69819-integration.json) records each reference the same 105 successful client comparisons across the installed SDK, HTTP and MCP. Those comparisons cover both sides of a New York daylight transition and an eastward day change in Tokyo.

The engine, server and browser types, lint, formatting and both focused proof histories passed. The synthetic browser setup does not announce operations in production. Combined contract, shared proof, performance and release checks remain open.
