# Gantt task dates

## RT-24

Add Gantt to the private date views. Use the same date fields, interval clipping and timeline axis. Give each scheduled task its own row in chronological order, with a stable ID as the tie breaker. Page after numbering the full visible set. Render only the tasks near the viewport while keeping the scroll extent and task positions stable. Offer day, week and month zoom without changing the stored dates.

Expose the Gantt mode through recordGrid.schedule with a required scale of day, week or month. A resize contains the record, new start and new end dates, both inclusive. Return exactly the changed date edits and keep previews read only. Resize and move are mutually exclusive. Other modes do not take a scale or resize. Reject a reversed span, inaccessible record or non-editor change. Use the existing schedule result and submit nonempty edits in one exact revision change using the request and seen data from the preview.

Verify an editor dragging a task edge, keyboard date entry and a second viewer seeing the stored change. Exercise an offscreen task in a large project, stale changes, retries, undo, redo, independent export and reopen, viewer and tenant boundaries, and parity between the installed SDK, HTTP and MCP.
