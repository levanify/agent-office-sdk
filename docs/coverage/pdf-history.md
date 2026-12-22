# PD-13. Reverse PDF edits after changing pages

A PDF author can leave the edited page and undo or redo a change without moving back to it. Personal navigation does not create a document change or consume an undo step. A second reader on the edited page sees both transitions without gaining editing controls. Reloading must show the redone text and preserve neighboring artwork.

Use the existing public history operations. A local draft exposes `history` and `historyStep` with revision, direction and change identity. A service editor reads `fetch` with `what` set to `history`, then supplies the returned change ID in `undo.of`. To redo, undo the resulting reversal ID. A mixed text and page insertion change has one history identity. Reverse all its objects and references together, including after restart. Verify the physical page order and text in exported PDFs and keep the original upload unchanged.

Test the installed client, HTTP and MCP on identical input. Require that a duplicate request with the same change token returns its original response, two competing reversals make only one effective write and a fresh attempt to reverse an already reversed change fails. A viewer cannot read history or reverse a writer's edit. A different tenant cannot discover it. Do not count private navigation state as file history or claim that the local draft stack persists when the saved PDF is reopened.

An interrupted undo and redo must also preserve the identity of a PDF link created after a story. Save and reopen between the two directions. Reapplying the text may allocate font and stream objects. Those objects must leave both the recorded page and annotation IDs available for their own redos. Refuse operations on occupied objects and keep existing checks on unsupported pages and annotations.

A refused multi-command edit is distinct from an accepted undo. A refusal must leave the current export byte-for-byte unchanged, including allocation of PDF object numbers. Confirm this after a valid page insertion followed by an invalid command. A subsequent accepted edit must receive exactly the references it would have received without that failed attempt.
