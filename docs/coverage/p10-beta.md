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
