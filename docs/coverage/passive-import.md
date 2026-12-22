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

## Local SDK observations

The [three cases](../../packages/checks/src/engines/passive-import.test.ts)
at `bd9cc854c252c288180d55ce4857a90283f4b686` exercised unchanged product code
from `6f04eca9a20e188baf74b87654ed0008b0dfce37`. Bun 1.5.0 ran all three in
one worker with 132 assertions. Each workflow opened, edited, exported and
reopened a synthetic package twice.

| Package | Observed after export and reopen |
| --- | --- |
| DOCX | The first paragraph changed from Draft to Reviewed. The linked picture still referenced its external image relationship. |
| PPTX | The slide retained its 2,500 ms advance and slow push transition. Its picture still referenced the external image relationship. |
| XLSM | The local product changed from 6 to 15. The external source remained cached with value 123. The workbook link, web connection, query table, macro-enabled content type and five sentinel bytes survived. |

All input and output package checks passed. Both passes recorded zero calls to
host link and upload readers, global fetch, eval, Worker and WebSocket, and Bun
spawn, spawnSync, connect and file. The repeat also recorded zero calls to the
global Function constructor. An initial instrumentation attempt observed Zod
4.6.7 compiling schema validators on first use, including when creating a blank
workbook. Monitoring that entry point begins after this initialization. Each
workflow verifies its own doubles and restores runtime properties in a finally
block. No executable macro or real script was included.

These observations apply to the named synchronous entry points only. The tests
do not monitor arbitrary OS calls, independently held function references or
operations scheduled after disposal. The WORK-K1 claim remains partial. No new
product implementation or first failure is claimed.

The focused rerun included the new file and the existing document files,
document and deck session, workbook session and whole workbook file suites.
All 40 cases in five files passed with 375 assertions. Focused lint and
formatting passed. The structural audit reported zero errors and all 1,492
entries still on hold. The coordinator owns the combined development checks.
