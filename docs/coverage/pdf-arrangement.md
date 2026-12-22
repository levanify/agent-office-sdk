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
