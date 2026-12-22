# Gantt task dates

## RT-24

Add Gantt to the private date views. Use the same date fields, interval clipping and timeline axis. Give each scheduled task its own row in chronological order, with a stable ID as the tie breaker. Page after numbering the full visible set. Render only the tasks near the viewport while keeping the scroll extent and task positions stable. Offer day, week and month zoom without changing the stored dates.

Expose the Gantt mode through recordGrid.schedule with a required scale of day, week or month. A resize contains the record, new start and new end dates, both inclusive. Return exactly the changed date edits and keep previews read only. Resize and move are mutually exclusive. Other modes do not take a scale or resize. Reject a reversed span, inaccessible record or non-editor change. Use the existing schedule result and submit nonempty edits in one exact revision change using the request and seen data from the preview.

Verify an editor dragging a task edge, keyboard date entry and a second viewer seeing the stored change. Exercise an offscreen task in a large project, stale changes, retries, undo, redo, independent export and reopen, viewer and tenant boundaries, and parity between the installed SDK, HTTP and MCP.

## Focused verification

The [first failure](evidence/rt-24-6a3d170d-red.json) at 6a3d170d rejected the Gantt request. At 166c1f12, the editor resized a task by dragging the finish edge, changed zoom and checked the resulting dates in a separate viewing session. In a 204-task table it initially rendered fewer than 60 task bars. Scrolling revealed the last task and removed the first from the viewport. Keyboard editing changed the last task and a later concurrent edit invalidated an open resize.

The [installed SDK, HTTP and MCP comparisons](evidence/rt-24-166c1f12-integration.json) matched 31 observations per surface. Seven clean regression groups passed 39 tests in 21 files with 685 assertions. Strict engine, browser and server types, lint, formatting and RT-24 proof history passed. Combined action registration, shared proof, performance and release checks remain open.
