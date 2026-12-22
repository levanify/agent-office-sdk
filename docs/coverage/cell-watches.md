# SH-46 and CMD-SPREADSHEET-SET-CELL-WATCH · Shared watches

A workbook editor may add or remove a shared watch on one cell from the
Trace panel or setCellWatch. Each watch uses the sheet and stable axis
identities of its target. Every authorized reader sees the watched flag
on that cell and can list watch locations in the workbook outline.
Select a watch to return to its cell. Show the latest displayed value
even after editing another input. Watching must not modify a cell value
or replace its formula. A blank target is allowed.

Use the sheet view revision for conflicting writes. Reject malformed
addresses, protected sheets, deleted targets, duplicate adds, absent
removals, unsupported native watch markup and additions beyond 1,024
per sheet. Preserve unrelated view settings and unknown data. Save in
the snapshot and worksheet cellWatches. Follow row and column identities
through structural edits and undo. A removed target no longer resolves.

Verify typed builder and command, discovery, undo, redo, retry and
concurrency. Check viewer and cross-organization boundaries, exact native
worksheet entries, reload and visible editor values after recalculation.
Trace continuation and expression evaluation are distinct requirements.
