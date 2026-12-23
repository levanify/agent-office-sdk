# DO-14 · Private heading folds

## Visibility

Use the original heading ID throughout. A collapsed heading hides all deeper rows until the next heading of equal or lower depth. Preserve nested folds when a parent closes and opens. Recompute visibility in outline order after a subtree moves or a heading disappears. Folding changes the current view only. It does not write to the document or change another reader's view.

## Session

Expose document.collapse on the session action when Documents are installed. Keep the established editor grant for remote session controls. Local readers can independently fold in the editor. Remote state belongs to one organisation, person, credential and file. Never export a view, commit it to document history or allow one agent to operate another viewer's screen. Return the current document revision, ordered visible heading IDs, folded IDs and undo and redo availability. The caller can inspect a newer revision after a move. Require a current sequence and document revision for a change. Reject nonexistent headings and stale edits. Retire the view on close or expiry.

## Verification

Open a document under two different viewers. Collapse nested headings under one of two identical parents, move that subtree and re-expand it one level at a time. The other viewer still sees every heading. Match the private session workflow over the installed SDK, HTTP and MCP. Check retry, revocation, sequence guards and isolation. Compare tool discovery with document-only, PDF-only and mixed hosts. Retain deck consent requirements and PDF navigation behavior.

## Focused evidence

Revision `1121531c6d35f25ec4b813b5f05bb4ec7f12ca4e` exposed two failures. The document-only host [listed zero session tools](evidence/do-14-1121531c-red.json) for an authorized agent and the input validator [rejected a valid start](evidence/action-session-1121531c-red.json). A separate browser timeout at that revision came from clicking a covered move button. Revealing the control first verified the existing editor behavior at `309b2ee0` before changing the server.

At `ef26f0394c8e742cd98403eca1ad2c1e391ac94b`, 43 tests in 16 files passed. Two browser readers kept separate visibility after moving duplicate headings. The [client report](evidence/do-14-ef26f039-integration.json) links [54 observations](evidence/do-14-ef26f039-observations.json) for the installed SDK, HTTP and MCP. Each client checked 18 results including concurrent requests, close, retry, stale sequence and revision, nested undo and redo and denied access. The same run matched the previous 24 expected [task results](evidence/do-13-ef26f039-integration.json), 24 [line numbering results](evidence/do-25-ef26f039-integration.json) and 60 [PDF navigation results](evidence/pd-03-a949f215-clients.json) after combining the shared action definitions.

At `82c5dc73704e8e62d6d612e27e5c1bcc12ec7515` an additional case passed seven assertions. Removing a heading cleared its fold history. A second credential for the same person had no access to the original session. After advancing the synthetic clock past the reported lease, the session was unavailable. Removing workspace access blocked both HTTP and MCP inspection.

The server holds private views in memory. A new view replaces the old one for the same credential and document. Each view expires two minutes after start or the last change. A server accepts up to 500 live views, retains 64 undo operations per view and refuses outlines above 5,000 entries. The document revision remains unchanged by folding.

Keep DO-14 partial. No native Office or timing trial ran here. Server and browser type checks passed. Recheck the inherited PDF engine declarations with the integrated manifest correction in `2346861d`. Final registration of the shared action changes, combined checks and release gates remain with integration.
