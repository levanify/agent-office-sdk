# DO-14 · Private heading folds

## Visibility

Use the original heading ID throughout. A collapsed heading hides all deeper rows until the next heading of equal or lower depth. Preserve nested folds when a parent closes and opens. Recompute visibility in outline order after a subtree moves or a heading disappears. Folding changes the current view only. It does not write to the document or change another reader's view.

## Session

Expose document.collapse on the session action when Documents are installed. Keep the established editor grant for remote session controls. Local readers can independently fold in the editor. Remote state belongs to one organisation, person, credential and file. Never export a view, commit it to document history or allow one agent to operate another viewer's screen. Return the current document revision, ordered visible heading IDs, folded IDs and undo and redo availability. The caller can inspect a newer revision after a move. Require a current sequence and document revision for a change. Reject nonexistent headings and stale edits. Retire the view on close or expiry.

## Verification

Open a document under two different viewers. Collapse nested headings under one of two identical parents, move that subtree and re-expand it one level at a time. The other viewer still sees every heading. Match the private session workflow over the installed SDK, HTTP and MCP. Check retry, revocation, sequence guards and isolation. Compare tool discovery with document-only, PDF-only and mixed hosts. Retain deck consent requirements and PDF navigation behavior.
