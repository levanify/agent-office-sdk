# Portable contact tables

## Acceptance

RT-01 and CMD-RECORDS-CREATE-TABLE extend the [contact provider](table-provider.md). An agent with editor rights creates a contact schema once even when the same change is retried. Invalid or duplicate definitions, viewers writing, and cross-organisation requests cannot change the base. Two editors starting at one revision cannot both commit exact-revision changes. The refused writer can reread the winning change. Undo restores the previous contact. The table, record, and field IDs and original display values survive a server restart.

ACTION-DOWNLOAD adds the records format. A server advertises that format only with the records provider. A viewer can download the current visible contacts, an editor can export an earlier revision and an outsider cannot obtain a link. Reject a partial selection, numbers-only output, other file kinds and inappropriate rendering options. Preserve all prior format choices. WORK-K2 covers the advertised schema and WORK-R1 retains the existing Office download path.

The attached .records file is a version 1 UTF-8 JSON base. Preserve the field order, labels and kinds, required flags, table and row identity, Unicode, punctuation and display strings. The typed reader must reopen those bytes. Uploading the same bytes and creating a records file produces an independent base at revision zero with its own title. Reconstruct the same normalized values. Reject corrupted or unsupported snapshots before storing a new artifact. Do not accept Office import or advertise Office support on this provider.

Compare synthetic expected values and refusal codes against the installed typed client, HTTP and MCP. Record the observations separately. A successful internal round trip leaves browser, editor, native interoperability and performance obligations open.

## Original attachment

RT-01 also requires an editor to retrieve the original .records upload byte for byte under its uploaded name. This includes noncanonical JSON spacing and the original embedded title. A viewer must be refused. A current export reflects the new artifact title. An empty base with no upload has no original. The production worker must preserve these distinctions. HTTP description and MCP tools must expose records downloads only while the provider is installed.
