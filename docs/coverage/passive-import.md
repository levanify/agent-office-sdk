# F06 passive Office import and export

## Scope and acceptance

Original F06 requires files to remain passive. Exercise the public local SDK sessions
under WORK-K1. The earlier Word case in [files.test.ts](../../packages/checks/src/documents/files.test.ts)
observes a missing image on the page. Add a complete external relationship, and
measure attempted reads and execution while the SDK handles actual ZIP bytes.

- In DOCX and PPTX, point a picture at a linked URI. Read local content, edit
  unrelated content, export a full copy and reopen it. Verify the local edit and
  inspect the picture relationship in the copied package.
- In XLSM, include a referenced external workbook, an on-load web connection
  with its query table, and a tagged VBA part containing only inert sentinel
  bytes. Read and recalculate local cells, then export and reopen. Inspect the
  package for the external link, query and unchanged sentinel bytes.
- Require zero calls to the host's link and upload readers and to the observed
  runtime fetch, dynamic evaluation and process launch entry points. Use
  synchronous test doubles restored after every case. Use local-only addresses,
  no active content, no remote requests and no native application.
- Check each input and output package for broken relationships. A successful
  open alone cannot prove the rule.

This is retrospective verification. Retain the original cases and existing
release holds. These checks cover ordinary SDK operations on synthetic files.
They do not certify native Office, the server or any deferred VBA feature.
