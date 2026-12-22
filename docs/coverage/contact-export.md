# Portable contact tables

## Acceptance

RT-01 and CMD-RECORDS-CREATE-TABLE extend the [contact provider](table-provider.md). An agent with editor rights creates a contact schema once even when the same change is retried. Invalid or duplicate definitions, viewers writing, and cross-organisation requests cannot change the base. Two editors starting at one revision cannot both commit exact-revision changes. The refused writer can reread the winning change. Undo restores the previous contact. The table, record, and field IDs and original display values survive a server restart.

ACTION-DOWNLOAD adds the records format. A server advertises that format only with the records provider. A viewer can download the current visible contacts, an editor can export an earlier revision and an outsider cannot obtain a link. Reject a partial selection, numbers-only output, other file kinds and inappropriate rendering options. Preserve all prior format choices. WORK-K2 covers the advertised schema and WORK-R1 retains the existing Office download path.

The attached .records file is a version 1 UTF-8 JSON base. Preserve the field order, labels and kinds, required flags, table and row identity, Unicode, punctuation and display strings. The typed reader must reopen those bytes. Uploading the same bytes and creating a records file produces an independent base at revision zero with its own title. Reconstruct the same normalized values. Reject corrupted or unsupported snapshots before storing a new artifact. Do not accept Office import or advertise Office support on this provider.

Compare synthetic expected values and refusal codes against the installed typed client, HTTP and MCP. Record the observations separately. A successful internal round trip leaves browser, editor, native interoperability and performance obligations open.

## Original attachment

RT-01 also requires an editor to retrieve the original .records upload byte for byte under its uploaded name. This includes noncanonical JSON spacing and the original embedded title. A viewer must be refused. A current export reflects the new artifact title. An empty base with no upload has no original. The production worker must preserve these distinctions. HTTP description and MCP tools must expose records downloads only while the provider is installed.

## Verification

The first run at `5d6a03d3` rejected the requested format in the action schema, published no records option, refused a valid archive and returned a format error instead of a download. Both client suites reached the same missing format. At `b9a6be1e`, a real worker could export the current snapshot but the server incorrectly required Office writing for the original attachment. Retrieving the stored upload directly after the existing editor and tenant checks repaired that path.

On `fe69f601f716c1fbb5a0dfc4ce9822791e3b84c0`, 22 tests passed with 320 assertions in 10 files. Reproduce on an isolated test database with Bun 1.5.0.

```sh
bun run test --workers=1 packages/checks/src/server/contact-{attachment,review,clients,tables}.test.ts packages/checks/src/served/contact-{tables,export}.test.ts packages/checks/src/factory/action-contracts.test.ts packages/checks/src/server/{copies-to-refresh,installed-products,format-availability}.test.ts
```

The [RT-01 comparison](evidence/rt-01-fe69f601-integration.json) records 26 observations on each of the three clients. [CMD-RECORDS-CREATE-TABLE](evidence/cmd-records-create-table-fe69f601-integration.json) uses a 12-observation subset per client. The SDK uses the offline installed core action client with an authenticated local transport. HTTP and MCP each use the same typed requests on independent servers. Conflict cases interleave two agents at a shared revision and require the stale exact-revision write to fail. The attachment case uses the file worker. WORK-K2 has additional discovery evidence and WORK-R1 has a regression check for the shared download path.

Both rows remain partial. The opt-in server accepts flat contacts only. Native Excel compatibility, interactive editing, performance qualification and complete release evidence remain open. Published edit approvals are unchanged.

## Production registration and ownership

RT-01 and CMD-RECORDS-CREATE-TABLE must also work on the same production host as Boards. Enable both provider options and verify that HTTP and MCP list only their separately announced edits. Use a test-local announcement for table creation and frame creation, without changing the published list. Create and inspect both kinds on that host, restart and verify that the file workers retain the frame and schema independently.

RT-01 distinguishes an upload from the artifact created with it. The [upload policy](../../packages/server/migrations/007-cleaning.sql) restricts an upload to the person who submitted it. A second editor in the destination workspace cannot use that person's upload ID to create a file. The submitter must still be able to import it. The [create action](../implementation-plan.md#10-one-list-of-actions-mcp-server-and-api) gives the resulting file the destination workspace's access. Under the [download contract](../../packages/core/src/actions/download.ts), any current editor on that artifact can retrieve the original bytes, even after adding another table. A viewer can read the visible contacts but cannot retrieve the original. Refused imports must leave no artifact.

The [combined production-host case](../../packages/checks/src/server/contact-ownership.test.ts) passed 26 assertions at `7abd0d9f248efb71d30360877d680b16ec422711` using Bun 1.5.0 and an isolated PostgreSQL database. Run `bun run test --workers=1 packages/checks/src/server/contact-ownership.test.ts`. HTTP and MCP each reported only the selected operation for each provider. Both refused the other editor's attempt to import the pending upload with `not_found` and search found no records file. After the uploader imported it, the editor added a second table. The viewer read both tables, the normalized contact and the independent frame after restart. Original retrieval returned `not_allowed` for the viewer and returned the initial filename and exact bytes for the other editor over each transport.

The first execution passed against existing behavior. This extends the earlier comparisons with a production-worker test. The installed SDK measurements, published announcements and app provider settings remain unchanged.
