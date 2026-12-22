# BO-19 and BO-19-EXT · Board schedules

Use the [schedule view](../coordination/units/boards/BO-19.md) contract. An explicitly announced setCalendar on a layout host accepts a linked source, a standalone plan, or null to remove the calendar. Keep original hosts closed. Read the selected frame by ID to inspect the plan and its ancestor visibility or locks. Preserve both forms across session reopen. A template copy carries standalone dates and drops the live reference.

For a standalone calendar add tasks with stable task IDs, ISO civil dates, nonnegative lanes and optional finish-to-start links. Allow a delay in whole days. Refuse invalid, duplicate, missing and cyclic tasks. Update the start and finish together with a setCalendar request whose calendar has kind resize, the task id, start and end. Shift affected successor dates while retaining their duration. Keep all changed dates in a single undoable Board edit.

For a linked schedule store only the file ID, table ID and two distinct date field IDs. Check current Records access and field types when binding or restoring. Given the Board id, frame and observed revision as boardAt, fetch the current child table with recordGrid.columns in start and end order and a Gantt schedule. Use a bounded date window and return clipped offsets, lanes, record IDs and dates. Refuse hidden frames, substituted fields and unrelated projections. Allow viewing locked calendars. To change a linked range, preview a resize as an editor of both files and send the exact returned field changes with the same schedule under boardAt. Recheck both versions, permissions, locks and planned values. A child edit has its own undo and retry behavior and leaves the Board revision unchanged.

Exercise linking, source resize, dependency reflow and visible bars in the editor and through installed SDK, HTTP and MCP. Verify stale dates, unauthorized access, restore, reopen, retries, hidden ancestors, read-only users and invalid data with isolated fixtures. Keep actual provider, Office exchange, performance and protected registration checks separate.

## Focused verification

The prior Board submission was `9e9682b5`. Schedule build `8aeb060f` passed affected engine, server and browser types, lint and formatting. All 263 cases in 93 files passed with 4,425 assertions. The [81 client observations](evidence/bo-19-8aeb060f-observations.json) cover 27 comparisons each on the installed SDK, HTTP and MCP. BO-19, BO-19-EXT and CMD-BOARD-SET-CALENDAR share this exercise.

- `df6f7794` exposed the missing host command and the wrong access refusal. The editor could not start with the unimplemented command announced, so that startup failure is excluded from the behavioral evidence.
- `067c7992` connected the host, scope checks and resize command. `2a95f74b` added a lock case. Both mounted cases then failed on absent controls. The new lock case supplies the browser failure receipt. `07b77186` exposed the controls and passed both workflows. A separate viewer observed the date update in Records and read the standalone successor dates after reopen.
- `8aeb060f` exercised clipped leap-day dates, declined unrelated fields, child and Board retries, undo, stale versions, hidden and locked ancestors and standalone reflow. Shared Board comparison cases were repeated on that revision.

The first release still requires the combined contract registrations, full run, performance and native checks where applicable. This verification uses the local Records provider and does not cover an external calendar provider.
