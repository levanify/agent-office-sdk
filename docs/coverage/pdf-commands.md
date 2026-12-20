# PDF edit discovery

CMD-PDF-SET-BOOKMARKS is a child of PD-05 and ACTION-EDIT. CMD-PDF-SET-LINK-TARGET is a child of PD-06 and ACTION-EDIT. Both expose the editor-only version 1 request on a local PDF draft. An agent may inspect the name, role, input schema, example, description and refusal reasons without access to file contents. Do not expose internal mutations, stored undo values or protected pages in the descriptor.

- For setBookmarks, provide the current nonnegative revision and an ordered entries array with up to 512 titled one-based destinations and zero-based depths. Reject malformed titles, invalid tree structure and absent targets. Reopen the exported PDF and compare the title, page, depth and order.
- For setLinkTarget, provide the current nonnegative revision, stable annotation ID and one-based target. Discover the real ID from the read projection. Reject absent links and destinations outside the document. Preserve the annotation rectangle and source page after reopening.

Both descriptors must use the exact strict request validators executed by the draft, including the revision. Reject unknown fields and missing revisions before mutation. On repeat of a successful request return the current revision without adding a history entry. Refuse a stale conflicting request. Undo returns the prior visible state and redo restores the saved result. Require editor authority before opening a draft. Only the local caller supplies the role. Server authorization, tenant isolation, remote discovery, hosted transport tests and independent viewer comparisons remain separate release requirements.

Discovery is independent of PDF size. Keep per-operation validation proportional to bounded request size. The command registry must reject removed descriptors and schema drift.

## PD-05 and PD-06 with interleaved objects

Support classic cross-reference files where a live annotation or page follows outline objects. Saving a replacement or removal must preserve the object numbers, rectangle and page destinations of unrelated objects. Remove the superseded title bytes and record interior vacancies in the free chain starting from object zero. Preserve the generation of existing free entries. Never repoint a retained reference to a discarded object. Reject overlapping cross-reference entries or dangling references before writing. Maintain the 50,000-entry and 16 MiB limits in linear time and space.

A viewer cannot create the draft. An editor can remove the tree, undo to the original bytes, redo to the same export, reopen and add bookmarks or edit the link without changing its ID. Verify both saved files in an independent PDF reader. Encrypted, incremental and compressed cross-reference files remain outside this contract.
