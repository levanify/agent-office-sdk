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

## Focused checks

At f36e5129 the SDK rejected setCellWatch and returned the wrong
refusal for an absent watch. Both failures are retained. The browser
case at 19c398a6 could not start before registration because the
announced operation was missing. Only its green run is counted.

At ca4845c0 the SDK passed 30 assertions, including direct inspection
of cellWatch in worksheet XML, row insertion, row deletion and undo,
snapshot and XLSX reopen, stale revision, blank and protected cells.
At f6687e46 the typed builder passed and the browser exercised viewer,
editor and unrelated organization access, live values, navigation, retry,
undo, redo and XLSX (29 assertions). All 399 spreadsheet edit tests
passed, including positive replay and negative command cases. Engine,
server and browser types, focused lint and formatting passed. The live
registration matched the pinned command exactly. Sixteen local proof
records checked against 295 files.

The new command history and the shared schema records for SH-65, BO-01,
RT-01 and CMD-SPREADSHEET-SET-NOTE need combined checks. No native
Excel trial was run. No additional expression-evaluation coverage is
claimed by this watch change.
