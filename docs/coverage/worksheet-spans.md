# SH-04 · Review a merge before replacing cells

A merge keeps the first populated cell in reading order, moving it to the top left if necessary. Merging across keeps the first populated cell of each row. Before any move or deletion, show the affected addresses and destinations, leaving the original values in place. A refused client request must identify which cells move and which would be removed without embedding their contents. Use an authorized content read for values. Keep the existing would_lose refusal and contentMayGo confirmation contract. Summarize large selections with a bounded sample and an exact count.

In the editor provide both modes and show the affected values. Require explicit approval for displacement, reset it on mode changes and prevent stale approval from applying to new content. A split restores separate cells and keeps the anchors. Undoing the merge restores displaced values and formulas. Check the downloaded regions and values, rejection on protected or stale edits, retry and inverse through the installed SDK, HTTP and MCP. Preserve source, protection and visibility rules on every affected range.

## Observations

At `2a5a3a44` the [public command](../../packages/checks/src/engines/displaced-cells.test.ts) reported two affected cells without identifying them. The [editor](../../packages/checks/src/beside-chat/worksheet-spans.test.ts) opened zero merge review dialogs after the same selection. It previously attempted the edit immediately and had no way to select the across mode.

At `d5382d6c` both paths use the same ordered set of moved and removed cells. The editor shows ten examples and the affected count. It discards approval when the mode changes and disables submission after another edit. The engine tests checked formula recovery, both row spans and the source safeguards in 40 cases with 108 assertions. The editor passed 14 assertions including another editor updating B2 during review. The command registry checks passed five cases with 1,193 assertions after separating the handlers from the command table.

At `fd094090` the [client checks](../../packages/checks/src/server/worksheet-span-clients.test.ts) matched 42 observations across the installed SDK, HTTP and MCP including downloaded spans, a denied range, a stale request, retry and undo. The shared edit builders also carry range access commands. All 27 SH-71 and CMD-SPREADSHEET-RANGE-POLICY observations matched the original `9611511b` reports, which remain in the repository. Together the four client cases passed 142 assertions.

To inspect a merge as an agent, read the authorized range with fetch before acting. Without explicit displacement permission, a merge that would remove or move content returns would_lose and up to ten actions by cell address. Review the affected range with the person and supply contentMayGo only with that approval, using exactRevision to bind the decision to the reviewed revision. The refusal does not disclose cell text. Source removal and other protected edits require their own authorization.

The [owner and editor policy check](../../packages/checks/src/beside-chat/range-permissions.test.ts) passed 16 assertions. All 51 focused cases and 1,473 assertions passed. Engine, browser and server type checks, lint and format passed. The checks do not establish native Excel compatibility, combined history or release readiness.
