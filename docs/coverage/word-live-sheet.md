# DO-42 · W01, L01, L04 and CMD-DOCUMENT-ADD-TABLE

A document editor can insert a live spreadsheet range, edit the child sheet inside the document, verify recalculation and return to the same cell in the document. An agent can inspect that range, write to the underlying spreadsheet with its own permissions and revision, then update the linked table explicitly.

## Placement and review

Add a source variant to document.addTable. Choose where, artifact ID, a sheet-qualified rectangular range and the revision seen in preview. Preserve ordinary content, conversion and nested placement. Never mix source with literal content or conversion. Limit a live range to 500 cells and the document's existing 63 columns. A stale preview, missing source, unavailable value, bad shape or an unauthorized source must leave the document unchanged. Do not disclose private values to callers without source access.

A linked Word table stores real table cells and the existing Word linked-number fields. Preserve its values and relationships through DOCX and editor reopen. Recognize a live range only when every cell maps one-to-one to a consecutive rectangle on the same source. Preserve ordinary linked numbers and tables. The spreadsheet and document keep distinct revisions and undo histories.

## Editing

Offer a preview in the table workflow. Changing the spreadsheet or range invalidates the preview. Allow an authorized editor to select the live table, use the standard sheet editor in place and change an input. Verify a formula result changes there before updating the Word table. Use the reviewed source revision on every refresh. Returning restores the document caret. Recheck access when opening the source. Keep the existing Word values on permission loss and hide subsequent changes. Follow the missing source rule from the implementation plan on deletion. Show [number missing] and report the links as gone with no current values. Do not let a stale preview or inaccessible source overwrite another session's changes.

## Proof

Exercise valid and invalid placement, refusal without mutation, retried insertion, source review, read and update permissions, competing edits, independent undo and returned-file checks. Verify separate observations over the installed SDK, HTTP and MCP. Keep the slide sheet provider's existing behavior. Native Word, performance, deployment and release qualification require separate evidence.
