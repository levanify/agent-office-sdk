# DO-58 · Discussions on a document selection

A discussion follows the cited words across paragraph splits and joins. A split within the words retains the first fragment, as specified by the original collaboration rule. Replacing selected words keeps the discussion on their replacement. A concurrent edit to the same words can invalidate a proposed comment.

When deletion removes the selection entirely, the thread remains in the discussion list with its original identities, replies and state. Report the same deleted-place label used for missing blocks. Keep it out of paragraph-specific results and never attach it to matching words typed later. Undo must restore the exact quote and redo must restore the deleted indication. A paragraph comment remains attached to a surviving paragraph. Leave the behavior of links and source references unchanged.

Check the installed SDK, HTTP and MCP as a commenter, a viewer and a foreign caller. Inspect discovery, retry, stale revisions, resolution and reopening. Exercise the discussion panel, saved document and DOCX exchange, including older comment parts without reply metadata. Record the native Office hold separately.

## Deleted selections

The [service case](../../packages/checks/src/server/deleted-selection.test.ts) at `15f1be68` found the root and reply on the surviving paragraph after deletion. The separate [imported Word case](../../packages/checks/src/documents/imported-discussion.test.ts) at `faf94f8b` found the same problem with explicit range markers. The [first failure](evidence/do-58-removed-15f1be68-red.json) and [imported failure](evidence/do-58-imported-faf94f8b-red.json) are retained.

At `1140fd4d` a collapsed word selection gets a detached anchor through the existing reversible steps. For imported comments the model compares the marked span before and after the change. Moving the markers to a different paragraph still carries the thread. The reader and discussion panel already identify a missing place. The native snapshot preserves the discussion. Word export excludes detached threads because they have no valid marker location. Restricted views continue to hide missing anchors.

The first service rerun stopped in fixture setup because the margin sorts root discussions by generated ID. After review, `22aebba8` sorted only the three distinct fixture texts before comparison. All identity, reply, place, paragraph scope, undo, redo and retyping assertions remain. The original module SHA256 was `4c7f53643e51901660204ee447548888bea8c878d4c8a85991dc3f787b715c20`. The amended digest is `03ec052ed84fc45e83af4defb3891ed8643a9a36c7d46687144e9d6f13d0544c`. The coordinator owns the joint history check.

All 22 document cases passed with 50 assertions, including prior concurrent edits, imports, replacements and splits. All 20 server cases passed with 86 assertions. A synthetic legacy comment part with no extension or paragraph IDs retained its newly added reply, selection and resolution across two DOCX exports and imports. Native Word testing remains open.

## Client and editor checks

On `9de49c5a` the [installed client and transport cases](../../packages/checks/src/server/range-discussion-clients.test.ts) passed all three tests with 72 assertions. The [63 observations](evidence/do-58-9de49c5a-observations.json) compare the same 21 outcomes for each client. A commenter found the original thread after another user split and rejoined a paragraph. A repeated reply yielded one stored response. Resolution, undo, redo and reopening preserved the thread. A DOCX round trip retained the quoted words, authors, reply and closed state after the sentence moved.

The [editor cases](../../packages/checks/src/beside-chat/range-discussions.test.ts) passed both tests with nine assertions. A commenter followed a moved sentence, replied, resolved the thread and reopened it after a page reload. An owner reopening the document saw the lost citation without a link to the old paragraph.

Strict engine, server and browser type checks, lint and formatting passed. Joint history validation, combined checks, applicable performance and native Word evidence remain open.
