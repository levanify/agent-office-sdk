# RT-01 • Served contact records

WORK-A1 uses the existing records artifact and its stable table, record
and field IDs. Host installation of contactTables must be explicit and
independent of Board support. A default host advertises neither records
nor record metadata. A worker without this option refuses record requests,
including reads, comparisons and copies. Request data cannot install it.
A production host must separately announce its supported edits.

For RT-01 serve createTable, addRecord, setField and deleteRecord to
editors. Restrict the provider to flat tables of text, email, phone and URL
fields. Reject richer snapshots and attempts to store richer tables or
structured rows. Validate required fields on every write. Return the
original display, field ID, kind and normalized value for each field,
including null for an absent optional value. Keep text as entered.
Reject an invalid batch atomically. A repeated request has one effect.
Undo and a restart retain the previous display and typed values.

Fetch object pages without a place to list tables with field definitions.
Use a table ID for its ordered rows and a row's returned place for
a single record. Expose stable addresses through outline and text too.
Changes to field values must invalidate row marks and appear in search
and comparison. Confirm the same synthetic values through the typed
SDK and loopback HTTP and MCP. Viewers may read current records only.
Reject viewer writes and cross-organisation reads. Do not expose previous
values through viewer changes.

C02 and M04 retain the protected lifecycle schemas and existing revisions.
Apply only the following ordered additions against the last fingerprint.
Create and search take records on installed hosts. Open kind vocabularies
on search, fetch, create, edit, undo, restore and merge include records.
Fetch objects may include fields or a record with its table ID and cells.
Reject a missing, mismatched or reversed fingerprint as for Boards.

Preserve default Office import formats and editor menus. This subset
provides no browser editor, import or export, native validation, richer
table features, performance qualification or release approval.
