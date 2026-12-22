# DO-31 and DO-32 · Inspect table layout

## Style

Set table widths with setTableLayout and style cells with setTableCells. Inspect documentCell.format on a selected table cell. Return widths in points for the columns under that cell, its total width, the effective background, vertical position, first paragraph alignment and the top, bottom, left and right border settings after applying styles. Report a missing fill or border as null. A change to a shared edge must be reflected on both sides. A cell spanning multiple columns retains the sum of their widths after resize and DOCX reopen.

## Continuations

Inspect documentCell.flow for the stable row ID, repeated header count and whether the current row may split. On a paginated server include the ordered drawn fragments of the requested cell. Identify the one-based physical page and row for each fragment, whether it is a repeated heading and its frame in points. A row continued on the next page keeps the same identity. A header that repeats when a table crosses a page is not extra document content. Omit fragments when pagination is unavailable. Use the caller's authorized document and preserve the existing size limit. Historical display from 2026-12-19 must have exactly the older fields.

## Checks

Change column width, cell fill and alignment through the editor, preserve the result through reload and compare the stored DOCX widths and border values. Exercise a short page with a repeated heading followed by a body row that can fit on a fresh page. Toggle splitting to move the complete row to the next page. Confirm which copies are repeated and that the document texts and row identities stay unchanged. Verify invalid changes atomically, stale writes, undo, retry, viewer and tenant restrictions and the normalized client comparisons. Keep native Word and performance qualification separate.

## Focused evidence

At `c461ac483fd2f4a45572c7578d7b2d24caec5c4b` the exported file already contained the expected shared edge on both sides, and the renderer repeated the header over both pages. Neither [style](evidence/do-31-c461ac48-read-red.json) nor [row flow](evidence/do-32-c461ac48-read-red.json) appeared in inspection. The reply parser accepted a [negative width](evidence/do-31-c461ac48-reply-red.json) and an [empty row ID](evidence/do-32-c461ac48-reply-red.json). The initial browser run missed the point unit in the width label. After that test correction the actual server rejected the renderer's undeclared border spacing. The cell reply now includes spacing.

At `a320400653210160dfaa2690ca59c3e86e024938`, all seven focused cases passed with 88 assertions. A merged cell resized to 210 points across two columns kept its position, fill, alignment and shared edge through DOCX reopen. The original historical reply matched exactly without the new properties. The browser changed cell and row settings, reloaded and undid a change. The row split over two physical pages, moved intact to page two and split again after undo. Its original ID stayed stable while the heading repeated.

The [style](evidence/do-31-a3204006-integration.json) and [flow](evidence/do-32-a3204006-integration.json) reports describe the same 36 observations, 12 per client. A further 212 tests passed with 717 assertions. Replays matched [24 task results](evidence/do-13-a3204006-integration.json), [54 heading session results](evidence/do-14-a3204006-integration.json), [24 line counter results](evidence/do-25-a3204006-integration.json) and [33 merge results](evidence/do-30-a3204006-integration.json).

The server requests fragments only for selected cells within the existing 4,000-block limit. Without a page provider the local SDK returns row policy without fragment geometry. Browser and server type checks, source lint and format passed. Recheck the inherited PDF declarations on the integrated revision. Keep both capabilities partial until combined contract registration, full verification, Word comparisons and performance evidence.
