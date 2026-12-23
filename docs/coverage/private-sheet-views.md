# Private spreadsheet filters

## SH-22 acceptance

Two editors of one shared table can keep the same view name with different predicates, see different matching rows at the same time and both edit a row visible to both. The resulting workbook contains both changes. A private filter never changes the shared row visibility, calculation or edit history. Existing one-off and tab-only personal filters stay available.

Expose spreadsheet.filterView on the existing session action to editors. Inspect returns this signed-in person's saved views for this workbook. Save accepts a range or table and the same typed predicates as fetch. Restore uses those predicates on current cell values. Remove, undo and redo change only this private set. Save and restore work across restarts and sign-ins. Preserve the original range by its cell identities after sheet renames or row changes. Withhold inaccessible targets and refuse invalid predicates. Check role, tenant, current file revision, expiring session and private sequence. A repeated change must have no second effect. Simultaneous changes to one person's saved set cannot silently overwrite each other.

Keep saved views outside the file and shared organisation archives. Bind ownership to the authenticated organisation and person. An authorised editor can transfer their own criteria through inspect and save. Never accept an owner supplied by the caller. Support bounded input and history. Keep private criteria out of replay receipts.

Verify with a real isolated database, installed typed SDK, HTTP, MCP and simultaneous editor sessions. Preserve discovery of the other session providers, spreadsheet selection, object cursor isolation and existing archive checks.

## Operation and focused results

Use Data → Personal filters → Account views. Choose a name, column and comparison. Add another condition to intersect predicates. Save to account stores a snapshot of the criteria. Apply saved uses the latest values on the current sheet. Refresh after an intervening workbook or account change. A saved filter remains private even when the editor changes the underlying cells. Removing an account entry leaves an already applied tab projection in place until cleared.

For editors, session command `{ "action": "spreadsheet.filterView", "step": "inspect" }` returns the private sequence, lease and screen. Send the returned session, sequence and screen revision on save, remove, undo and redo. Use a table or headed range as place and a named filterView as view when saving. Specify replace only for an existing name. Read through fetch object with the returned current place and criteria. A deleted or protected target has no current place. It can still be removed. References follow the selected cells. An expanded table beyond the original range needs a replacement save.

Each person can save up to 24 views and 16,000 serialized characters per workbook. A write advances the private sequence and renews the 20 minute lease. Inspect after expiry obtains a fresh lease with the saved criteria and clears one-step undo and redo. The lease and sequence can identify a retry without copying criteria into its receipt. The database binds the person and organisation through row policies. Views stay on the original installation. Account holders can inspect and transfer their own criteria. No account-specific transfer requirement was found in the existing workspace migration policy.

At `06e6de8a0`, session rejected inspect as invalid. `5d846815f` adds the service and private storage. `925f27e69` showed that the editor lacked Account views and the outline lacked discovery. A read-only MCP connection omits session from its tool list. `efaeaa37f` checks the exact list and protocol rejection and retains the HTTP and SDK authorization checks.

At `22d11c391`, 19 editor and 31 service tests passed across eight suites, including worksheet selection, legacy tab views, organization moves and reply size limits. The installed SDK, HTTP and MCP each returned the 27 expected outcomes. Focused strict types, lint and formatting passed. The dedicated first-failure and integration records are bound to SH-22. Combined verification and release qualifications including performance remain open.
