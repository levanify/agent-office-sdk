# PD-29, PD-30 and PD-31. PDF text markup

Use search to find visible text in a supported PDF. Pick a result to highlight its glyphs, underline them, or strike through them. Any user who may read the file can inspect the approved markings on a page with `fetch`, `what` set to `object` and `place` set to `pdf.markup 1` for page one. Bound the results and follow the next cursor. Provide the stable ID, style and current displayed geometry. Keep the live snapshot limited to the page count.

An editor supplies a revision, one-based page and one to 256 matching glyph quads from the search result in displayed page points. Mark only a contiguous selection of visible glyphs. Reject fabricated geometry, clipped or unavailable glyphs, duplicates, stale revisions and unsupported source streams. Use `highlight` with a six-digit RGB hex color for a translucent mark. Use `underline` or `strike` with a style containing the RGB color and line thickness between 0.25 and 4 points. Keep line positions tied to the baseline or middle of each selected glyph. Reuse text on wrapped lines and across adjacent runs. Refuse unsupported changes to marked text if they would invalidate the selection.

Persist each mark with a standard PDF annotation, its native quadrilaterals and normal appearance. Keep page and annotation references intact, including link annotations. Do not execute actions, styles or arbitrary streams from imports. Render the same selection in the editor, thumbnails, print and saved file. Check a wrapped phrase, a rotated page and text spanning different styles. Check the physical result in an independent renderer.

Verify installed actions separately from HTTP and MCP. Exercise discovery, inspection, permissions, tenant isolation, rejected input, atomic rollback, conflicting edits, retry, restart, export, undo and redo. Observe an editor and independent viewer, including persistence after reload. Preserve the original bytes. Keep unsupported PDF formats, external signoff and performance visible.

### Search while saving

After marking text, wait for each pending edit or undo to finish before accepting another search. A search field accepting keystrokes while its Find button ignores Enter loses input. Hold an undo response while a second viewer receives the saved change. Require the search field to stay disabled until the editor is ready, then confirm the next search works by pressing Enter.

### Undo acknowledgement and the saved file

For ACTION-UNDO, include an optional integer revision only on a completed single-file undo or redo without folder changes. Report the final revision even when undoing multiple changes in one file. Return the original result on retry. Multi-file, folder-only and mixed outcomes have no single revision. Keep approval, review and refusal paths unchanged.

For PD-04 and PD-29, if the undo response arrives first, keep search disabled until the local file reaches that revision. Hold back live changes while another viewer sees the undo. Check the editor recovers from a missing notification by fetching the saved file without submitting another undo. Verify redo across a reconnect. Keep supporting prior successful replies without a revision.

To isolate a lost notification, keep the editor socket open when the PDF service requests a reload and closes its upstream connection. Drop only that notification and upstream closure. Forward new connection greetings. An editor with no connection at all must remain offline. For a separate reconnect trial, let the server request a reload normally but hold the snapshot reply after the socket has rejoined. Check search remains disabled until the editor sees the restored page. Do not erase the waiting state during that handover.
