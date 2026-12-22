# PD-13. Reverse PDF edits after changing pages

A PDF author can leave the edited page and undo or redo a change without moving back to it. Personal navigation does not create a document change or consume an undo step. A second reader on the edited page sees both transitions without gaining editing controls. Reloading must show the redone text and preserve neighboring artwork.

Use the existing public history operations. A local draft exposes `history` and `historyStep` with revision, direction and change identity. A service editor reads `fetch` with `what` set to `history`, then supplies the returned change ID in `undo.of`. To redo, undo the resulting reversal ID. A mixed text and page insertion change has one history identity. Reverse all its objects and references together, including after restart. Verify the physical page order and text in exported PDFs and keep the original upload unchanged.

Test the installed client, HTTP and MCP on identical input. Require that a duplicate request with the same change token returns its original response, two competing reversals make only one effective write and a fresh attempt to reverse an already reversed change fails. A viewer cannot read history or reverse a writer's edit. A different tenant cannot discover it. Do not count private navigation state as file history or claim that the local draft stack persists when the saved PDF is reopened.

An interrupted undo and redo must also preserve the identity of a PDF link created after a story. Save and reopen between the two directions. Reapplying the text may allocate font and stream objects. Those objects must leave both the recorded page and annotation IDs available for their own redos. Refuse operations on occupied objects and keep existing checks on unsupported pages and annotations.

A refused multi-command edit is distinct from an accepted undo. A refusal must leave the current export byte-for-byte unchanged, including allocation of PDF object numbers. Confirm this after a valid page insertion followed by an invalid command. A subsequent accepted edit must receive exactly the references it would have received without that failed attempt.

## Focused verification

The first service trial expected a page number before accounting for both newly allocated text objects. The corrected fixture checks page reference 8. The browser trial now explicitly revisits page one after a reload from page two. Each trial checks the two readers' independent page selections before reload.

At `54b42bfa912c3a78b4a8aeb035d76734955b1d74`, the engine refused replay of both an inserted page and an annotation after restoring a story. Undo had dropped the highest numbered object. Redo reused that reference for the next stream. At `9fe53e0c`, keeping a free slot fixed both replays. Existing service tests then caught a regression in allocation after failed batches. At `7cf2b1dc63b553ee7a03419c0994915c4d1ab049`, the installed client and HTTP reported page 9 where the accepted batch should have allocated page 8. The PDF provider now restores its exact pre-request state on refusal. An accepted undo retains the vacant reference for replay. Occupied references remain protected.

On `4713e8376c61c80280b57d75edf96dcae7dcf0e1`, the PDF engine passed 95 cases with 1,012 assertions and the service passed 30 cases with 1,205 assertions. Four browser cases passed with 30 assertions covering history, insertion, bookmarks and link regions. All 19 [history observations](evidence/pd-13-4713e837-clients.json) matched on each of the installed SDK, HTTP and MCP. Existing service comparisons were repeated on the same build. The focused server and browser types, lint, formatting and scoped engine checks passed. Independent native and performance verification and the combined gates remain open.

The two new engine failures have isolated first-failure receipts. The later allocation assertion extended existing service test titles, so it is recorded here as a regression observation and does not receive separate first-failure credit.
