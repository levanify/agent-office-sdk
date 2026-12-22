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

## Install and inspect

Install `contactTables()` from `@office/server` alongside the other
providers passed to `createServer`. Pass `contactTables: true` to a
separate `fileWorkers` pool as well. With `startServer` a single
`contactTables: true` selects both. Keep the host's existing announcement
list and add only approved promises with their actual dates. The keys are
`edit records createTable`, `edit records addRecord`, `edit records setField`
and `edit records deleteRecord`. Installing alone publishes no new promises.

An agent can fetch `{ id: 'records', what: 'capabilities' }` before creating
a file. Once it has a file ID, fetch capabilities again with that ID and
`place: 'records.createTable'` for the input, example and effective access.
Create an artifact of type `records`, then edit the file with commands
such as the following. Use the returned table and row IDs in later calls.

```ts
import type { TableEdit } from '@office/table'

const create = {
  edit: 'createTable',
  label: 'People',
  fields: [{ id: 'f_1', kind: 'email', label: 'Work', required: true }],
} satisfies TableEdit

function add(table: string): TableEdit {
  return { edit: 'addRecord', table, values: [{ field: 'f_1', display: 'A@EXAMPLE.org' }] }
}

function change(table: string, record: string): TableEdit {
  return { edit: 'setField', table, record, field: 'f_1', display: 'new@example.org' }
}
```

Read the latest revision and use the request, seen and generation values
for each edit. Reuse the same change ID and payload on retry. Read with
`what: 'object'` and the table ID as `place` after adding the first row.
Its email display remains `A@EXAMPLE.org` and its value is `A@example.org`.
Pass the returned change ID to undo. A viewer must fetch a fresh snapshot
after an edit, which keeps undo history restricted to writers.

## Focused evidence

The starting revision was `b0078251`. The contract at `5f164603` preceded
the transport and discovery failures at `e77843b4`. HTTP refused to
describe an installed records host. The worker test initially lacked a
table dependency. With a literal synthetic fixture at `40a8a3a4`, both
worker checks showed failed tasks instead of the expected creation or
controlled refusal. The [HTTP failure](evidence/rt-01-e77843b4-db-1-red.json),
[pool failure](evidence/rt-01-40a8a3a4-worker-1-red.json) and
[socket failure](evidence/rt-01-40a8a3a4-worker-2-red.json) are linked to
unchanged cases. The original SDK and discovery failures are archived
separately at [T13](evidence/rt-01-e77843b4-served-1-red.json),
[A02](evidence/rt-01-e77843b4-served-2-red.json) and
[A08](evidence/rt-01-e77843b4-served-3-red.json). Their shared test file
now checks the entire indexed text. Its changed digest excludes these
three historical failures from fresh proof.

The provider was implemented at `3a9d2dbf`. The search assertion was
strengthened at `cd8067a4` and the immutable examples and stored
constraints were finalized at `742d9b2c`. The [new action fingerprints](records-revisions.json)
continue from the exact prior Board revisions. The original specifications,
action history and protected reference data remain unchanged.

At `742d9b2c`, 24 cases passed in eight focused suites for contact
validation, record snapshots, discovery, Board and contact providers,
worker selection and lifecycle contracts. Another five cases passed
in four suites using isolated PostgreSQL and loopback HTTP and MCP.
The records case covered host announcements, creation, search, typed
reads, atomic invalid edits, retry, restart, role checks, organisation
isolation and undo. The Board restart regression passed but emitted
one connection-closed diagnostic. The same diagnostic occurred in an
isolated rerun of the Board case. The records case emitted none.

The shared inspection contract also participates in SH-65. The retained
Excel workbook matched its original SHA-256. Both direct inspection of
the saved comment XML and a [new SDK import](evidence/native/sh-65-replay-742d9b2c.json)
read the expected note at B3. No Office application ran in this check.

Strict engine, server and browser type checks passed. Changed-file
lint and formatting passed for 26 files. The structural
audit reported 1,492 registered, 1,492 on hold and zero errors. It checks
the evidence links separately from a full run. RT-01 remains partial.
The missing surfaces include concurrency, export, browser, editor,
performance and native checks. The integrated comparison, performance
and native receipts and full execution remain open. The next provider work is to
open the contact table in the editor and check two writers changing the
same record before a retry and an undo.
