# PDF Bates numbering comparison

The isolated PD-28 and CMD-PDF-BATES case at `99d7c3ee0` failed because the draft lacked bates. Build `46ba03624` passed the file checks. The original browser trial expected session undo to survive an editor reload. The trial at `6ad3c9df3` instead checks live undo and redo, viewer reload, then editor reload with saved labels and a fresh undo stack. That trial passed with 15 assertions. Three file cases passed 65 assertions and eight registration and atomicity cases passed 99.

The existing O01 query rejected the first reservation table grant. A query allowed to read artifact identifiers could not inspect their organisation. The migration at `bd2ffd3b43dccd91205ca22af465f32ca23128e0` allows that column under the existing tenant policy and leaves label values outside the select grant. All four isolation cases passed unmodified. The twelve V08 organisation transfer tests passed, including table registration. Those tests did not transfer a numbered PDF. Three provider and tenant cases passed 94 assertions. The installed SDK, HTTP and MCP each matched 25 observations, including a concurrent allocation, undo, permission refusal, retry and restart. An upload of a numbered PDF collided in the original organisation and succeeded in a separate organisation.

## Independent extraction

At that revision open pageBytes(2, true, false, false) and placedPdf() separately. Use an editor draft with shelfContext. Assign all pages at revision zero using prefix DOC-, minimum four digits and starts 99 and 101 respectively. Save each PDF, reopen with the SDK, inspect the page index, then compare pdfinfo and pdftotext with layout preservation.

Poppler read both first pages as rotated 90 degrees and both second pages as upright. It returned the original AB and DOC-0099 on the first page, DOC-0100 on the next, and DOC-0101 and DOC-0102 on the picture file. The text and picture files have SHA-256 digests `fe2871929693c069827dbfe64998fa2a6968cd04d33d019a568932ed4582fc57` and `4fcc57ae7b1db38322b271dc2f1b5c43040c046d7da1b18aa3c97c4ab0bc0e94` respectively.

## Limits

The caller allocates each file separately using the next start shown in the editor. An active organisation reservation prevents an overlapping assignment. Independent extraction does not qualify visual placement in a desktop viewer. Full checks, external verification, performance, central registration and owner approvals remain separate.

## Numbered transfer follow-up

At `dc339fbc24e14be08fcdc023d931036394ded7f6` the dedicated service case uploaded the two-page picture file, assigned DOC-0009 and DOC-0010, binned it and rejected a colliding upload. It restored the numbered file, moved its organisation through the encrypted archive with explicit user mapping, and opened it through a new account on the destination. Both page labels remained visible there. Uploading the numbered bytes again still returned changed_since. The test used two isolated local databases and real HTTP file transfers.
