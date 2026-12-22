# Record schedule links and a frozen plan

## RT-25 and CMD-RECORDS-SET-DEPENDENCIES

An editor can replace a table’s finish-to-start links between stable record IDs in two date fields. Use whole-day lag, where zero means the day after the predecessor finishes. Reject duplicates, missing or unscheduled tasks, self links and cycles. Keep at most 1,000 links. Link edits never move the task dates. Empty links clear the constraints. The table has one active schedule field pair. Reject a different pair while links or a baseline remain. Prevent deletion of a referenced task.

Show links and successor conflicts separately from the dates. Use a topological preview that preserves each task duration, moves only late successors and respects the latest of multiple predecessor constraints. In a table schedule read, set preview to true to request proposed date changes as an editor. Never apply them while reading. Reject an oversized plan, a mixed preview and resize or move, or a preview that would move an item outside the visible selection without review. Commit the reviewed edits together with exactRevision, the base revision, request and seen data from the read. Check the revision again on the editor button.

## RT-26 and CMD-RECORDS-FREEZE-BASELINE

An editor can freeze the selected dates once. Derive dates and an immutable baseline ID from the artifact and operation context. Never accept supplied historical values. Show that baseline revision and the original span and signed drift in calendar days for each matching scheduled item. A newly added task has no original span. Reject overwrites and prevent deletion of a captured task. Undo of the capture removes the frozen plan and redo restores the same ID and dates. Changing dependency links does not rewrite the snapshot.

Keep these commands within the existing scalarFields opt-in and normal editor authorization. Preserve plans in the version 1 records snapshot, strict import, undo and redo, original file download and independent reopen. Do not expose plan dates through hidden columns or another tenant. Exercise the browser, local engine, installed SDK, HTTP and MCP, including malformed data, viewer restrictions, concurrency and retries. Existing deployment announcement decisions remain unchanged.

## Focused verification

The pre-implementation revision ec36d4d4 failed four provider checks. The previous provider returned no edits for the new commands and could not reopen a records file with a plan. Earlier iterations b81b49f4 and 6185eb63 exposed the same missing commands. Their test fixtures needed the request attempt's nested refusal and the RawEdit command type. The retained evidence uses the corrected, extended cases on ec36d4d4. Before the last implementation changes, a pending capture could still accept outdated dates and a link could point to an unscheduled record. The final provider compares the pending capture with the current schedule and requires both dates while linked.

Product 2cd095d7 passed 78 focused tests in 34 files with 1,051 assertions. The browser exercised a writer and viewer, rejection of a cycle and a stale preview, a reviewed shift across leap day, undo, redo, reload and unlinking. The installed SDK, HTTP and MCP agreed on 43 observations per surface, including discovery, refusal without writes, isolated organizations, exact revision checks, retries and independent reimport. The four claims refer to these same 129 measurements. Engine, server and browser type checks, changed-file rules and formatting passed.

The integrated revision must bind the command definitions and fetch schema, recheck shared source evidence and run the release checks. Performance, native interoperability and owner decisions remain separate.
