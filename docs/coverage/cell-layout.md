# DO-31 and DO-32 · Inspect table layout

## Style

Set table widths with setTableLayout and style cells with setTableCells. Inspect documentCell.format on a selected table cell. Return widths in points for the columns under that cell, its total width, the effective background, vertical position, first paragraph alignment and the top, bottom, left and right border settings after applying styles. Report a missing fill or border as null. A change to a shared edge must be reflected on both sides. A cell spanning multiple columns retains the sum of their widths after resize and DOCX reopen.

## Continuations

Inspect documentCell.flow for the stable row ID, repeated header count and whether the current row may split. On a paginated server include the ordered drawn fragments of the requested cell. Identify the one-based physical page and row for each fragment, whether it is a repeated heading and its frame in points. A row continued on the next page keeps the same identity. A header that repeats when a table crosses a page is not extra document content. Omit fragments when pagination is unavailable. Use the caller's authorized document and preserve the existing size limit. Historical display from 2026-12-19 must have exactly the older fields.

## Checks

Change column width, cell fill and alignment through the editor, preserve the result through reload and compare the stored DOCX widths and border values. Exercise a short page with a repeated heading followed by a body row that can fit on a fresh page. Toggle splitting to move the complete row to the next page. Confirm which copies are repeated and that the document texts and row identities stay unchanged. Verify invalid changes atomically, stale writes, undo, retry, viewer and tenant restrictions and the normalized client comparisons. Keep native Word and performance qualification separate.
