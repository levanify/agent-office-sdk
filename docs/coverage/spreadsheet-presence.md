# SH-63 · Shared spreadsheet edits

## ACTION-SESSION, E01 and T12

A signed-in editor or that person's authorized writing agent may publish one temporary selection per session and main workbook. Keep the live deck presentation commands, conditions, refusals and required screen status fields. Document the separate spreadsheet commands in the public action contract. HTTP, MCP and the installed typed client must use the same request and reply shapes.

Use `join` to share a cell or rectangle with a named sheet and current `baseRevision`. Return the selection session, its sequence, an expiry, the current workbook revision and selections of people in that room. Resolve the address once to stable sheet, row and column IDs. `observe` reads the current address as rows and columns move. `select` requires the same actor's session, the last sequence and latest workbook revision. Reject an absent cell, deleted or foreign target, stale sequence or stale file revision without publishing a selection. `leave` requires the current sequence and removes the selection immediately. Expire an abandoned session after 30 seconds. A new selection renews it. Observing or repeating a previous action does not. Discard the selection when file access changes or the owner connection ends.

Keep movement separate from edits, durable revisions, undo, holds and the content history. Share label and current visible address with authorized observers. Do not disclose other session keys, raw client identifiers, hidden draft selections, grant lists or internal places through this action. A read-only token or a viewer cannot publish a selection. Never allow a different session, workbook or organization to move it. Deliver the shared selection through existing editor presence so the grid follows the chosen cells after structural changes. Remove it when those cells are deleted.

Exercise retries and stale attempts across the installed SDK, HTTP and MCP. Verify current file rights, visible editor presence, simultaneous disjoint edits, typing holds, row and column movement, deletion, disconnect and expiry. Retain presentation tests. Shared sessions are temporary and have no Office or saved-workbook representation.

## Focused verification

The three cases introduced in `22a65546` all received `invalid` where `selecting` was required. The action accepted only presentation commands. Revision `459e1048` added a type-owned address resolver, the four session commands and shared room notifications. The original presentation control case and the three new cases passed with 75 assertions. Four more cases in `6eaaa8e9` passed with 165 assertions. These cover discovery, screen requirements, current file access, typing holds and 36 matching client observations.

The browser test in `e3619a54` passed seven assertions. It reads the agent's outline from the painted grid before and after two inserted rows, checks the observed D9:E9 selection, follows the editor's selection in the reverse direction, and sees the outline disappear on leave.

At `674b0be3` the client observations passed again. A separate guarded trial opened 50 distinct local WebSockets under two synthetic editors. All 100 agent moves reached all 50 clients on the expected cell, with 305 assertions. The nearest-rank p95 was 26.032 ms and the maximum was 66.768 ms, rounded up. The wrapper reported a maximum resident set size of 360,087,552 bytes. Host memory pressure was level 2 before and after, with no change in swapouts. The clients closed and the disposable host reported successful cleanup.

The records in `claims.json` are partial. The coordinator owns acceptance of the revised action contract and the integrated suite. A host restart or switch to another server ends the process-local session. The selection lease and the bounded retry cache do not promise persistent replay. The fan-out trial establishes local results only. The protected-sheet selection restriction needs a separate cross-check before qualification.

## SH-63, SH-70 and ACTION-SESSION · Protected selections

Use the same sheet selection rules for live sessions and the spreadsheet editor. A session may select a protected range only when every cell passes the current sheet's locked and unlocked selection options. Reject forbidden joins and moves with `not_allowed` and preserve the prior sequence and selection. A protection change clears a selection that has become forbidden. It must disappear from the live room and subsequent observations without ending the session. Reversing the protection does not restore a cleared selection without an explicit move. Test a mixed range larger than the editor's small-cell iteration path and a session with all selection disabled.
