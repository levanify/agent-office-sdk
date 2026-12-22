# S26 · Plain notes across the editor and agent clients

SH-65 and CMD-SPREADSHEET-SET-NOTE share one workflow. The `spreadsheet.setNote` command adds, revises or removes a plain note on a single cell. A separate discussion can have replies. The cell value survives all note changes.

## Editor acceptance

Use the running app with a shared spreadsheet. An editor should be able to find the note field from the Insert menu, add a note to a populated cell, save it, see it after reopening and use undo and redo. Verify the server state as well as the displayed text. A thread on another cell should remain usable. Check the warning on an attempt to put the wrong kind of annotation on an occupied cell. A commenter should see the discussion without seeing or editing the plain note.

While the editor types a revision, another writer saves a different note. Wait until that revision reaches the browser before saving the stale draft. The first save must warn the editor, retain the draft and leave the other writer's note intact. Only an explicit subsequent save can replace the other writer's version. Check deletion and the underlying cell after reconnect.

## Installed client, HTTP and MCP acceptance

Use independent synthetic workbooks and equivalent agent roles. Discover the file-specific operation, schema, example, required role and permission. Inspect the addressed cell. Invoke the discovered operation and repeat the same change ID. Require one acknowledged change, a stable cell identity and a single new revision. Inspect the stored value and note from a new session. Exercise removal, undo and redo by change. An intervening revision must prevent stale replacement. Neither a conflicting threaded comment nor a malformed note may change the original cell or advance the revision.

Check that restricted reads omit private note text, restricted edits fail, and another organization cannot inspect the file. Record independent expected values against observations from each client without recording session credentials or tenant identifiers. Compare every operation on all three surfaces. Keep browser evidence, installed package verification, independent Office results and performance measurements distinct.
