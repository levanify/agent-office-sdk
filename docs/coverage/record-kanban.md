# Kanban cards

## RT-20

Display a records table as ordered lanes. Use one visible single-choice field for membership and one visible decimal field for rank. Keep empty options, show an unassigned lane for an optional choice and order equal ranks by stable record ID. Card text uses the visible columns. Keep this a private view. Show the full table so that moving an item does not unexpectedly renumber rows hidden by a filter.

For a table object request, recordGrid.kanban selects group and rank. Return recordBoard with the lane IDs, labels, total counts and the ordered record IDs on the current page. The corresponding objects carry projected cell data in the same order. Bind continuations to the file revision, caller and view. Reject combinations with collection filters, sorting, grouping, color rules, dashboards or individual record details.

An editor can drag a card between or within lanes or choose a destination and a zero-based position. An optional move in the board read calculates the affected setField edits without changing the file. Submit these together with exactRevision and the revision, request and seen data of the board read. A completed move changes the status once and maintains the destination rank order. Repeating a move to its actual position needs no changes. Refuse unknown cards or options, non-editors asking for a move, invalid positions and moves larger than the existing edit limit. Never truncate an edit. Recheck live revisions before applying a drag.

Verify actual drag and alternate controls, independent viewer updates, retry, stale plans, undo, redo, access denial, page boundaries and exported order with the installed SDK, HTTP, MCP and the browser. Preserve the existing local SDK and row and field grant checks.
