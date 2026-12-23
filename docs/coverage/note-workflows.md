# S26 · Plain notes across the editor and agent clients

SH-65 and CMD-SPREADSHEET-SET-NOTE share one workflow. The `spreadsheet.setNote` command adds, revises or removes a plain note on a single cell. A separate discussion can have replies. The cell value survives all note changes.

## Editor acceptance

Use the running app with a shared spreadsheet. An editor should be able to find the note field from the Insert menu, add a note to a populated cell, save it, see it after reopening and use undo and redo. Verify the server state as well as the displayed text. A thread on another cell should remain usable. Check the warning on an attempt to put the wrong kind of annotation on an occupied cell. A commenter should see the discussion without seeing or editing the plain note.

While the editor types a revision, another writer saves a different note. Wait until that revision reaches the browser before saving the stale draft. The first save must warn the editor, retain the draft and leave the other writer's note intact. Only an explicit subsequent save can replace the other writer's version. Check deletion and the underlying cell after reconnect.

## Installed client, HTTP and MCP acceptance

Use independent synthetic workbooks and equivalent agent roles. Discover the file-specific operation, schema, example, required role and permission. Inspect the addressed cell. Invoke the discovered operation and repeat the same change ID. Require one acknowledged change, a stable cell identity and a single new revision. Inspect the stored value and note from a new session. Exercise removal, undo and redo by change. An intervening revision must prevent stale replacement. Neither a conflicting threaded comment nor a malformed note may change the original cell or advance the revision.

Check that restricted reads omit private note text, restricted edits fail, and another organization cannot inspect the file. Record independent expected values against observations from each client without recording session credentials or tenant identifiers. Compare every operation on all three surfaces. Keep browser evidence, installed package verification, independent Office results and performance measurements distinct.

## Results at 4bd5e6e7

The [browser case](../../packages/checks/src/beside-chat/cell-notes.test.ts) exercised the running app in two separate Chrome contexts. The editor found the note field under Insert → Comment. Adding a note on A1, undoing, redoing and reopening left the value at 37. A comment on that cell produced a warning. An MCP agent changed the note and added a discussion on B1 in one revision. The browser showed the discussion before the editor tried to save the stale draft. That save warned about the new text, kept the draft and preserved revision 5. A second explicit save committed the draft. The commenter had a disabled blank note field and could reply to the B1 discussion. After deletion and reload the reply remained, the note was absent and the cell still held 37 at revision 8.

The [client comparisons](../../packages/checks/src/server/cell-note-clients.test.ts) started a fresh local Office service and PostgreSQL database per surface. The [offline client fixture](../../packages/checks/src/server/installed-client.ts) packed the local core and its pinned dependency, installed them offline and compiled a strict TypeScript consumer. Each prepared send went through the installed public client in a separate process, with the authenticated service call handled by the test host. HTTP and MCP used their own local endpoints.

All three clients found the same editor command and accepted a single change despite a repeated submission. After restarting the service, a new agent session found the same cell ID and one history entry for the note at revision 3. Both restricted roles lacked the note and could not remove it. A foreign organization could neither discover the operation on the file nor inspect the cell. Invalid payloads and a batch with a conflicting discussion left the note intact. A concurrent replacement survived the stale attempt. Removal, undo and redo produced revisions 5, 6 and 7 with the underlying number intact.

The [SH-65 receipt](evidence/sh-65-4bd5e6e7-integration.json) and [CMD-SPREADSHEET-SET-NOTE receipt](evidence/cmd-spreadsheet-set-note-4bd5e6e7-integration.json) bind the same 23 observations on each of three surfaces. This is one shared run of 69 comparisons. Browser assertions are separate. The focused run included the [author regression](../../packages/checks/src/contracts/plain-note-author.test.ts) and the [original privacy cases](../../packages/checks/src/server/plain-cell-note.test.ts). Six tests passed with 169 assertions. The additional [Excel and performance work](plain-note.md), combined verification and release decisions remain independent.
