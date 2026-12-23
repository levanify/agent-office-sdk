# Running text in a saved PDF

The first PD-26 and CMD-PDF-PAGE-FURNITURE case at `d2cc9b03a` found the missing draft method. At `7f9a43bef` an insertion on an all-pages template accepted a page too narrow for its header. Build `db86556ab44124a503f724a7fc3f63f969f6dba4` checks the updated layout before committing either a single insertion or a batch. All three focused file cases passed with 47 assertions.

## Independent extraction

Use `pageBytes(2, true, true, true)` from physical-page.cases.ts and `placedPdf()` from placed-pdf.cases.ts. For each file open an editor draft. Apply `pageFurniture` to all pages at revision zero with header `Audit (file)`, footer `Page {page}/{pages}`, start 7 and padding 2. At revision one insert a 200 × 100 point page rotated 180 degrees after `3 0 R`. Save the draft. Reopen with the SDK and inspect the saved file independently using Poppler 25.07.0 with `pdfinfo -f 1 -l 3 -box` and `pdftotext -layout`.

| Input | Output bytes | SHA-256 |
| --- | --- | --- |
| Imported text | 3,601 | `41e2dbb3f865c683d3b14e896283dc48fa727516cbebac4ea56dc63bd139c8a3` |
| Placed images | 4,258 | `38d1360756bf3696cebf850415ea65f7f080d7967d8063bf804aaab6ab8cce22` |

Both readers reported pages rotated 90, 180 and 0 degrees in that order. Both files yielded `Audit (file)` on each page, followed by the respective footer `Page 07/3`, `Page 08/3` and `Page 09/3`. The first file also yielded its original `AB` on page one.

## Boundaries

A single template covers all pages or a fixed selection of up to 1,000 stable references. Clearing a template removes only generated text. Remove a selected page from a fixed template before deleting that page. Generated text uses printable ASCII and a regular Courier face. Edits require a supported classic PDF, enough space in each crop and an output within the existing file and object limits. Merge and split jobs reject the additional catalog metadata. A separately rewritten PDF that changes a managed stream cannot be reopened as an intact generated template. Independent text extraction does not qualify other renderers, native applications, performance, deployment or owner approval.

## Service and editor

A guarded local PostgreSQL run matched 23 observations for each of the installed SDK, HTTP and MCP. Checks covered reader and writer rights, outsiders, invalid placeholders, stale revision, retry, mixed-edit rejection, page reflow, download, original retrieval, undo, redo and restart. A separate browser case used a local command announcement for the editor and a second viewer. It exercised keyboard preview and application, live rendering during insertion, reload, removal and undo. It did not change production announcements.
