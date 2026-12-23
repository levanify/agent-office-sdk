# SH-47 · Follow saved workbook changes

An editor can opt into automatic updates in Links and sources while
that panel is open. Default to manual refresh. Start with the present
set of linked cells and no more than the 500 IDs accepted by updateLinks.
Check the same authorized source states the panel shows. Refresh
changed cells in one revision-checked edit, recalculate their dependents
and wait for the server to settle before considering another update.
Keep chart embeds, unbound external formulas and later links out of the
selection. Never enable oldIsFine or linksMayGo for automatic work.

Stop when the user pauses, closes the panel or undoes a refresh. Pause on
a changed binding, access loss, disconnection or rejected refresh. Defer
work while local edits remain unsaved or sources have not been checked.
Never open URLs or change an offline workbook to obtain a newer value.

Use the same updateLinks and trace operations for agents. Verify on an
imported workbook that submitted cache values are distinguishable from
checked source values. Exercise manual refresh, continued updates,
dependent recalculation, undo, a retried edit through both transports,
access restrictions and persistence. Server schedules outside an open
editor, mixed external expressions and native Office remain separate.

## Focused verification

At 6e094e32 the imported XLSX reported 12 and 13 before mapping, 57
and 58 afterward and a changed state after the source edit. The panel
offered only manual updates. The SDK regression at 2a215460 already
passed all 18 assertions. It covers selective updates, atomic refusal
for an unconfirmed, missing or offline source, a stale target revision,
snapshot persistence, undo and redo.

At 4c1fa03f the editor followed the authorized link to 81 and 82, then
92 and 93, advancing one revision each time. Undo restored 81 and 82
and paused updates. The same manual update request sent through HTTP
and MCP produced one change. An XLSX copy retained 92 and 93. Viewer
edits and a foreign trace were denied. The isolated browser passed
24 assertions. The 41 related SDK, link state and workbook cases,
browser and server type checks, targeted lint and format checks passed.

This is an explicit subscription for the lifetime of the open panel.
Closing it stops later updates. Access changes use existing trace and
edit checks. Revocation during an in-flight update, wider performance,
unattended scheduling, mixed formulas, native Office and integrated
release checks remain open.
