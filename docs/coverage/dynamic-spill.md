# SH-34, SH-38 and SH-39 · Resolve a blocked array

A sorted, filtered and deduplicated list occupies one rectangle or none.
An obstruction cannot be overwritten. The owner reports #SPILL! and each
spill reference follows the real extent when the region changes.

A blocked dynamic formula reports an optional `spillBlocker` on the typed
cell in a range, object inspection, HTTP and MCP. Give the first occupied
address in local A1 notation, ordered by row then column. A merged cell or
table blocks from the first intersecting address, even when blank. A value
of zero, a formula returning empty text and a different spill all count.
Cells filled by this owner are available. An error propagated to another
cell or an array exceeding the edge has no local address to report.

The editor's sheet check names the same address. The user can navigate
there, inspect the existing content and clear it if permitted. Recheck
after replacement, row insertion, undo, redo, reload and XLSX import.
The hint is live workbook state and must not replace a calculation error
or become a second copy in the exported package.

Test the observed address separately from Excel's saved width and height
offsets. Verify shrink, growth, error recovery, refusal, idempotence and
access from each applicable surface. Keep the existing Office trials and
release checks independent.

## Focused verification

At bda14e1f the SDK omitted C2 (formula returning empty text), C3 (merge)
and B2 (competing spill). At e560c535 malformed addresses passed client
validation. The common room check previously returned only a Boolean.
cbf5e60e exposes the obstructing coordinate and constrains the reply to a
local address through XFD1048576. At 16d15902 the editor only displayed the
error. 2305f396 adds the address to the sheet check. The browser cleared
C3 using Delete, verified recovery and changed the source in a retried
agent request. The copied XLSX recalculated independently.

17 SDK, core and calculator cases passed (127 assertions), five editor
regressions passed (9 assertions) and the isolated PostgreSQL Chromium
case passed (27 assertions). Lint, formatting, strict engine, server and
browser types passed. The three focused histories and seven shared
development histories passed. No protected reference changed.

Shared FETCH and cell schemas affect prior measured receipts for SH-65,
BO-01, RT-01 and DO-16. Preserve their original build evidence and
recertify against the combined revision. The blocked XLSX exercise here
does not replace the independent native application or performance runs.
