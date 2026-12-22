# PDF text on an editable page

## PD-08, PD-09 and PD-10

An authorized reader asks for a page's text box with `fetch`, `what` set to `object` and `place` set to `pdf.text 1` for page one. Show whether a blank page can take text or already contains an editable story. Expose the stable story ID, top-left box in points, point size, text, fit, styles, and each line's start, width and baseline. Report actual substitutions used to draw the selected text. Omit all story data from the page-count snapshot. Do not treat imported content or nonempty resources as blank. Keep the original PDF unchanged.

For PD-08, an editor inserts one Courier story per supported blank page with `setTextBox`, specifying the current revision, one-based page, integer box, point size and text. Replace existing text by ID. Limit input to 4,096 printable ASCII characters and line breaks, with at most 128 lines and 144-point type. Refuse invalid encodings, clipping, resource conflicts, hidden layers, unknown page content, conflicting edits and replacement that would discard styles. Undo of an insertion removes the text, its managed markers and the old stream from the saved copy. Redo restores the same text and identity.

For PD-09, `setTextStyle` changes only the selected zero-based, end-exclusive range on one line. Preserve glyph mappings, spacing and all other characters. Support Courier in normal and bold weights with an RGB color. Refuse other fonts or a range containing a line break. Permit clearing a style without losing text. Report substitute font faces for screen rendering. Preserve Courier and WinAnsi in the saved file.

For PD-10, `setTextBounds` moves or resizes the same story within the visible crop. Strict fit preserves explicit lines. Wrapping may insert soft breaks between characters without changing the logical text. Report clipping and refuse a box that cannot contain its glyphs. Preserve styles, page identity, other page content and explicit breaks.

Use the existing standalone reader and writer as the reference. Exercise all three registered operations on the installed SDK, HTTP and MCP, including discovery, role and tenant checks, stale and mismatched revisions, idempotent retry, mixed atomic edits, ordered history, restart and the saved and original downloads. In the live editor, verify a second reader sees creation, edits, moved and restyled text, reversal, reload and lockout from writes. Keep independent native and performance evidence separate.

## Waiting for an acknowledged edit

In the live editor a save can return over HTTP before its associated revision reaches the open document. Keep revision-dependent controls and completion observers waiting until the copy reflects that revision. Leave no gap between the outgoing request and confirmation. A restored connection may supply the revision by missed changes or by replacing the snapshot. Recover a lost notification without issuing the edit again, including on a quiet connection. A refusal or a closed file must not leave a wait behind.

On a synthetic page, hold the live update after a successful text edit. Until the matching revision is available the editor cannot change range, style, placement or text. While a new text value is still unsaved, prevent style controls targeting the old range. Repeat a quick text change, styling and resizing with a second reader. Verify recovery after a dropped notification, reconnect with a new snapshot, refusal and closure.
