# Record schedule links and a frozen plan

## RT-25 and CMD-RECORDS-SET-DEPENDENCIES

An editor can replace a table’s finish-to-start links between stable record IDs in two date fields. Use whole-day lag, where zero means the day after the predecessor finishes. Reject duplicates, missing or unscheduled tasks, self links and cycles. Keep at most 1,000 links. Link edits never move the task dates. Empty links clear the constraints. The table has one active schedule field pair. Reject a different pair while links or a baseline remain. Prevent deletion of a referenced task.

Show links and successor conflicts separately from the dates. Use a topological preview that preserves each task duration, moves only late successors and respects the latest of multiple predecessor constraints. In a table schedule read, set preview to true to request proposed date changes as an editor. Never apply them while reading. Reject an oversized plan, a mixed preview and resize or move, or a preview that would move an item outside the visible selection without review. Commit the reviewed edits together with exactRevision, the base revision, request and seen data from the read. Check the revision again on the editor button.

## RT-26 and CMD-RECORDS-FREEZE-BASELINE

An editor can freeze the selected dates once. Derive dates and an immutable baseline ID from the artifact and operation context. Never accept supplied historical values. Show that baseline revision and the original span and signed drift in calendar days for each matching scheduled item. A newly added task has no original span. Reject overwrites and prevent deletion of a captured task. Undo of the capture removes the frozen plan and redo restores the same ID and dates. Changing dependency links does not rewrite the snapshot.

Keep these commands within the existing scalarFields opt-in and normal editor authorization. Preserve plans in the version 1 records snapshot, strict import, undo and redo, original file download and independent reopen. Do not expose plan dates through hidden columns or another tenant. Exercise the browser, local engine, installed SDK, HTTP and MCP, including malformed data, viewer restrictions, concurrency and retries. Existing deployment announcement decisions remain unchanged.
