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
