# P10 · Sharing with a larger audience

The [original P10 cases](../capabilities.md) exercise the registered ACTION-SHARE contract and its governed decisions under WORK-K1. Apply the [copying rules](../implementation-plan.md#copying) to real saved decks and spreadsheets in a synthetic organization. The person and a connected agent have the same source and destination roles. Only the person may approve a request. Read the destination independently as the intended recipient before and after the decision.

* A wider workspace needs the file owner and an editor of the destination. An editor of the file cannot move it. Nobody gains access while the request waits. Repeating the approved request must return the same result.
* Creating from a restricted deck gives its maker a private copy, including when placed in a shared workspace. A viewer gets the visible slide without the speaker notes. For a recipient who cannot open the restricted original, only an owner of the restricted source can authorize sharing the copy. Preserve this rule through further copies. Check the positive case of an authorized owner as well.
* CMD-DECK-DUPLICATE-SLIDE must leave the speaker notes behind and tell the requester when the destination editor can only view the source. Keep the slide and the original notes intact. If the source and destination roles permit the notes, keep them. Recheck the required role if access changes before review or merge.
* CMD-DECK-LINK-TO and linked chart data must wait for confirmation when the model is private and the deck is shared. Approve the exact values for the named readers. The model remains private.
* For a conflicting draft, the reviewer cannot see the new number while permission is pending. Approving review lets the editor inspect the draft. Reject it with merge close and verify main retained its own text and revision. A draft with newly restricted speaker notes requires the original owner's decision before review or merge.

Use local server calls for people and the HTTP and MCP clients for agents. Only synthetic data belongs in these checks. Original review, measured performance, native Office and release decisions remain independent.

## WORK-R4 · Review across files

For a spreadsheet and a deck in one private draft, read the review token while the reviewer may see all copied notes. Grant a source viewer editor rights on the destination deck before saving. File revisions are unchanged. Revalidate the effective audience when saving the reviewed set. Refuse a non-owner's merge and keep both the spreadsheet and deck unchanged, even when the spreadsheet would save first. Restore the matching source role and merge successfully under a fresh change ID.

## Local development evidence

Baseline `b0078251c9b112b32cfa6cfd46cf2e6b4c048ec9` on codex/beta2-sharing. The [seven sharing cases](../../packages/checks/src/server/wider-audience.test.ts) ran against real synthetic decks and workbooks via the local server, HTTP and MCP. The [eighth case](../../packages/checks/src/server/review-audience.test.ts) exercised the two-file MCP merge. The implementation at `4afcb72d5963e1e7617a11ac38d1357f3949d417` passed all eight cases with 138 assertions. Strict server types and lint on the five changed source and test files passed.

| Contract | Observed before repair | Current behavior |
| --- | --- | --- |
| ACTION-SHARE | [Restricted copy](evidence/p10-188b5cca-copy-red.json) allowed a non-owner to request a wider audience. | The decision walks the recorded copy sources and checks the original owner's authority for new readers. |
| CMD-DECK-LINK-TO | [Unchanged approval](evidence/p10-188b5cca-linked-red.json) sometimes returned changed_since. The chart and statement switched order when the server rebuilt the request. | The server orders the full confirmation items consistently. Values, marks, sources, people and revisions remain bound to the decision. |
| ACTION-SHARE | A source viewer counted as an editor for copied notes at [review](evidence/p10-188b5cca-review-red.json). A [direct merge](evidence/p10-188b5cca-merge-red.json) skipped the check. | Review and merge compare newly carried parts with current readers using the same minimum role as a direct share. |
| WORK-R4 | [Review across files](evidence/p10-614197e7-files-red.json) merged after a change in the audience. | The server refuses the merge, keeps both main versions intact and accepts a fresh request after source and destination roles match. |
| ACTION-SHARE, CMD-DECK-DUPLICATE-SLIDE, CMD-DECK-LINK-TO | Workspace moves, initial filtering of slide notes and rejection of a reviewed linked draft passed on the first focused run. | Retained as acceptance coverage without first-failure receipts. |

All four expanded claims remain partial. These cases cover specified P10 scenarios, using synthetic agent sessions without model calls. They do not establish release qualification, a complete role permutation matrix, browser or native Office results, measured performance, or permission to publish.

The nine existing sharing and approval cases and five link-change cases also passed. The first passing multi-file run printed a database connection closure. A second run passed all seven assertions without that message. The first formatting check requested another pass over the revision mapping in merge.ts. The second pass changed only whitespace and all five changed files passed the formatter check. The coordinator still needs the combined clean-revision run.
