# PDF page arrangement

## Shared index for PD-20, PD-21 and PD-22

Identify pages by their PDF object references from the file, for example `3 0 R`. The page number is the one-based visible position at the current revision. The typed reader's pageIndex and paged object reads at `pdf.pages` report both. Each entry carries the effective crop in PDF user coordinates, user unit, normalized clockwise angle, incoming annotation IDs, ordered bookmark positions and destination names. Mark form dictionaries as unsupported. Unsupported annotations and unsafe page trees remain subject to the existing reader and writer limits. Never infer that a form is free of references.

Use a current page list for edits. Reject empty or duplicate selections, malformed references, absent pages, mixed invalid batches, unauthorized writers and stale revisions. Apply all requested pages atomically. Preserve the original download, support retries, undo and redo, and verify a fresh read after saving. Editor commands require both the matching announcement and editor authority. Verify the standalone SDK, installed action client, HTTP, MCP and browser with a second viewer and an unrelated tenant. Keep changes to the exact command inventory isolated and preserve all prior cases. Native readers, performance and commercial approvals remain separate.

## PD-22 and CMD-PDF-ROTATE-PAGES

Use rotatePages with distinct IDs and an absolute clockwise angle of 0, 90, 180 or 270. Write the effective orientation into the physical page. Keep the page's original crop, media, user unit and annotation geometry in file space. Recompute displayed dimensions, search quadrilaterals and visible link bounds from that same page transform. Leave unselected pages unchanged. Repeating an absolute angle must not compound the rotation.

## PD-21 and CMD-PDF-MOVE-PAGES

Use movePages with distinct IDs in the desired order. Place the selection immediately before the remaining anchor, or at the end with a null anchor. Maintain unselected relative order. Preserve page identity, inherited attributes, content, links and named and bookmark destinations. Reject an anchor inside the selection.

## PD-20 and CMD-PDF-DELETE-PAGES

Use deletePages with distinct IDs and destinationPolicy set to reject or an explicit redirect to a surviving page ID. Reject removal of every page. An editor must see affected destinations and form support before submitting. Reject dangling references without an explicit repair. Keep surviving annotations attached to their source pages and preserve their regions. Page removal preserves the original file and revision history. Use a separate secure redaction workflow when contents must be irrecoverable.

## Page workflow evidence

The independent first failures in f34eae33 reported absent pageIndex, rotatePages, movePages and deletePages methods. At 48ce0df8 the focused PDF suite and the insertion and arrangement service and browser suites passed 99 cases in 38 files with 1,263 assertions. The installed action client, HTTP and MCP each matched 50 arrangement observations. Strict engine, server and browser types, the repository rules, Bun lint, Oxlint and formatting passed. The browser followed the displayed page identity across a 180° turn, moved it behind another placement, confirmed removal and observed the live result after a viewer reload. Three local undo commands restored the original preview before a fresh editor reload. Session-local undo history ends on reload.

Editable text boxes on rotated pages need separate verification. Forms, unsupported PDF syntax and out-of-budget files remain outside the writer. Cross-provider integration, native readers, speed and release approval remain open. The focused result does not establish release readiness.

## Managed text on rotated pages

For PD-22 and CMD-PDF-ROTATE-PAGES, permit a quarter turn when the page contains a validated editable text box. Keep its bounds and line baselines in the original unrotated crop relative to the top left. Write rotation as a page attribute and preserve the story stream, font references, style, hard and soft breaks. Derive drawing coordinates from the same PDF transform used by search, including offset crops, regional rendering and thumbnails. Reject an invalid story as before. Reopen the result and check that it is still editable. Compare the installed client, HTTP, MCP and the browser, including visible glyph positions, undo and original download. Preserve each prior refusal outside the managed story case.

## Managed text evidence

At 0282c394 the first page turn on a wrapped editable story was refused as unsupported. The reader rejected rotated text boxes, the dictionary writer placed new page attributes after the validated story block, and glyph drawing ignored the page transform. At 06945731 a saved and reopened quarter turn keeps the text and editable bounds, search quadrilaterals and cropped drawing aligned. In the browser, the viewer checked decoded foreground pixels before and after the turn, on reload and after undo. All 100 focused tests passed across 39 files with 1,247 assertions. The installed client, HTTP and MCP matched 27 additional observations for a total of 177. Engine, server and browser types, custom lint, Bun, Oxlint and formatting passed. Forms, native readers and release performance remain open.

## Orientation of an originally upright image page

PD-22 and CMD-PDF-ROTATE-PAGES must add a page rotation when the source page has no explicit angle. Retain canonical managed image references, the original JPEG, image placement coordinates and the image’s own rotation. After a clockwise quarter turn, hit testing must follow the page transform. Save, reopen and undo must preserve these identities.

## First image angle evidence

The isolated 0614dc79 case observed an invalid object when adding rotation to an upright image page. The writer had appended the new angle after the managed image metadata. At 9d9e2923 it keeps that metadata in the validated order. All 101 focused tests in 40 files passed with 1,259 assertions. The 177 service observations and both browser trials passed. The first-angle case checked unchanged JPEG content and image angle, transformed hit testing, reopening, undo and redo. Separate PD-07 regression testing observed one timeout waiting for a layer movement in a second viewer. An isolated rerun passed. This branch predates the shared acknowledgement change and the cause of that timeout remains unconfirmed.
