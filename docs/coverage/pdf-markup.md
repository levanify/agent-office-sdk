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


## Focused checks

On f6bf5196 the draft registry lacked all three commands and the installed and transport discovery requests returned a refusal. The browser could not start with the three commands announced, before reaching its assertions. On 5708728d the engine and service passed, but a repeat browser search timed out after updating markup. A diagnostic repeat with extra reads passed. On 74003304 the focused reproduction held the HTTP undo response while a second viewer saw the undo. The input accepted typing while the Find button could not act. The field now waits for the same ready revision as the button.

The original markup browser trial still timed out on the next search after the field change. An event trace showed the HTTP reply arriving while the editor still displayed the old revision. It could enable the input and then replace it when restoring the file. On 687920c8, a single-file reversal of two changes, its retry after another edit, a single reversal and a redo omitted revisions 5, 5, 9 and 10. The service now returns the final saved revision for that one file. A denied viewer and a successful multi-file reversal received no revision.

The first silent socket trial on 687920c8 also blocked every reconnect greeting. The editor remained offline for 45 seconds. Discard that setup as evidence of lost notifications. An isolated repeat on e81b1ff3 dropped just the upstream reload and closure, keeping the browser socket open. Another let the connection rejoin and held the replacement snapshot. Both found the field enabled prematurely. On bee38950 the editor waits for acknowledgement of the saved revision, uses its existing recovery timer for a lost notification and waits through the replacement snapshot on reconnect. Both repeats restored search, then completed redo with exactly two reversal requests in each trial.

The focused rerun on bee38950 passed 102 PDF engine cases with 1,148 assertions, 39 PDF server cases with 1,629 assertions, 86 editor connection cases with 265 assertions, and 30 service undo cases with 391 assertions. Five PDF browser cases passed with 61 assertions. A separate browser group included a markup repeat, link regions and retrying the same undo after the agent lost its result. All three passed with 24 assertions. The same 129 installed SDK, HTTP and MCP observations cover the three markup operations. The independent renderer produced identical hashes on the final rerun.

The isolated proof check bound 43 rows and verified the PDF roadmap, session and undo histories. Integration still needs the central reader for 64 direct imports from the browser cases to server fixtures and 16 separate command specifications. The two original bookmark and link command cases need the combined historical inventory check for atomic-edits.test.ts. This branch leaves those checks open.

## Independent raster comparison

Render the synthetic first pages through Poppler 25.07.0 with pdftocairo at 288 dpi using the visible crop. Compare decoded RGB pixels on the original and the saved version. On the wrapped Alpha fixture from text-bounds.cases.ts the yellow translucent highlight changes 4,800 pixels across all five glyphs. On the 90 degree page from physical-page.cases.ts with unit 1 and text AB spanning two operators, separate one-point red lines change 176 pixels apiece. The underline is centered at displayed x 19 and the strikeout at x 23. No changed pixel center falls outside the selected glyphs or the intended one-point line. White paper under the yellow highlight remains visibly translucent.

The strict comparison through pdftoppm using the same Poppler version failed on the highlight edge. It changed 153 additional samples, each within half a pixel of the boundary. Both lines matched. Retain this rasterizer difference separately. The test with Cairo uses the original strict geometry, with no added tolerance.

| Sample | PDF SHA-256 | RGB SHA-256 |
| --- | --- | --- |
| Wrapped original | `50fcd6959013487ed404abc19744202caea008e11f1002ecfcf3df9f593decb8` | `b69caa3ef95a7f38e192ea332657e635d662112383c7b83d5566b2e6a1a5b037` |
| Highlight | `57dd0c0a09cc8e210d7534852973c6a3334b653ec99e2e47a08cb444cbb258d9` | `4b28c3ec7de86e6c1dd0115e0bc251fe9fb4c654ce5d133a6348b84b9643f7be` |
| Rotated original | `9f5fb9b4341a95d8a9ee882e5f4899512d213c188fa81c7cd06fe6d0b3704bdb` | `7dcadf4354fe71a47c25f6d8b4bbe8ea7ab362ed027f57c07925689676194354` |
| Underline | `c24cd9a59056a24af058bdf3794a4ea20eb3448ee57dd2fc00d632b6bbc03934` | `8324e1d581332e399ab129005a6c1ace992692f5fa396a3707cb49b07cd0c718` |
| Rotated original | `9f5fb9b4341a95d8a9ee882e5f4899512d213c188fa81c7cd06fe6d0b3704bdb` | `7dcadf4354fe71a47c25f6d8b4bbe8ea7ab362ed027f57c07925689676194354` |
| Strikeout | `2cac31b70a7a734ad57454374e4904b2b2409ca658f8b9143a67e363023df984` | `7ad7ab38d21e52123b1f9eb2bdd54fcdd51ec7a75f9878d6aae4ee644e10c925` |

These trials cover visible supported glyphs and managed annotation appearances. Editing text on a marked page is refused to prevent detachment. An external reader that rewrites the managed streams may produce an unsupported file. Wider reader compatibility, performance, combined checks and release approval remain open.
