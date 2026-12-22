# Private spreadsheet filters

## SH-22 acceptance

Two editors of one shared table can keep the same view name with different predicates, see different matching rows at the same time and both edit a row visible to both. The resulting workbook contains both changes. A private filter never changes the shared row visibility, calculation or edit history. Existing one-off and tab-only personal filters stay available.

Expose spreadsheet.filterView on the existing session action to editors. Inspect returns this signed-in person's saved views for this workbook. Save accepts a range or table and the same typed predicates as fetch. Restore uses those predicates on current cell values. Remove, undo and redo change only this private set. Save and restore work across restarts and sign-ins. Preserve the original range by its cell identities after sheet renames or row changes. Withhold inaccessible targets and refuse invalid predicates. Check role, tenant, current file revision, expiring session and private sequence. A repeated change must have no second effect. Simultaneous changes to one person's saved set cannot silently overwrite each other.

Keep saved views outside the file and shared organisation archives. Bind ownership to the authenticated organisation and person. An authorised editor can transfer their own criteria through inspect and save. Never accept an owner supplied by the caller. Support bounded input and history. Keep private criteria out of replay receipts.

Verify with a real isolated database, installed typed SDK, HTTP, MCP and simultaneous editor sessions. Preserve discovery of the other session providers, spreadsheet selection, object cursor isolation and existing archive checks.
