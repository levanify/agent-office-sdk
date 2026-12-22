# BO-18 and BO-21 · Live record cards

Follow the [Kanban](../coordination/units/boards/BO-18.md) and [record projection](../coordination/units/boards/BO-21.md) contracts. Enable bindRecords through the existing Board layout opt-in and explicit host announcements. Inspect the records source and table first. Let an editor attach a single-choice group field, a decimal rank and an ordered list of projected fields to a visible, unlocked frame. Save stable IDs only. Check current source access and valid fields on attach, undo and restore. An authorized Board editor can still detach a broken binding. Copies detach the source.

A Board object read describes the binding. For child object reads supply boardAt with the Board ID, frame ID and observed Board revision. Read the current bound table under the caller's own Records access. Use the existing recordGrid projection for lanes, counts and stable row IDs or request an ordered, grouped record view with an optional equality filter on a selected field. Preserve nulls and cell types. Never include an unselected cell in the projection. A filtered view does not support reordering. A hidden frame or ancestor cannot project data. A locked frame or ancestor remains readable but does not admit moves.

Submit a proposed move by record ID, option ID or null and zero-based position. Send the returned setField plan to Records as a single exactRevision edit, using its own current request, read marks and child revision. Include boardAt and the requested move. Verify both files and recompute the exact plan at save. Refuse substituted fields, targets, incompatible settings, stale versions and lost access. A move and its undo affect the child change log only. Preserve ordinary Records operations without a Board context.

Test discovery, retries, both stale revisions, permissions, tenant isolation, lock, visibility, detachment, copy, persistence and undo through local fixtures and the installed client, HTTP and MCP. Exercise dragging, alternate controls and filtered grouping in the browser. Keep performance, native exchange and protected registration checks separate.

## Focused verification

The local combined base is `1f072ab3`. Build `61bf2e48` passed the affected engine, server and browser type checks, lint and formatting. All 252 cases in 86 files passed, with 4,106 assertions. The [84 comparisons](evidence/bo-18-61bf2e48-observations.json) cover 28 observations on each of the installed SDK, HTTP and MCP. BO-18, BO-21 and CMD-BOARD-BIND-RECORDS share the same exercise. No private child cell is persisted in a Board snapshot. The browser showed the lane order and a separate viewer read confirmed the changed source rows.

- `87a3038b` failed on missing commands, context discovery and access handling. `54f80ea9` implemented the server path.
- `eb2179c0` showed the missing editor control. During development an unordered Records read could return rows in generated ID order. The corrected fixture in `dea3cd41` requests explicit title order and checks the actual rendered lane separately. It reproduced the missing control before `b383fc24`. Its receipt binds the corrected test.
- `c17e7d77` showed that a text field was accepted as a duration. The first failure omits generated synthetic identifiers. `61bf2e48` validates field kinds at attach and restore. The valid projection returned a two-hour group total and only selected cells.

Existing comparisons were repeated for Board source changes. The focused run does not clear inherited shared-source discrepancies on other rows, registration approvals, native checks, performance or release gates.
