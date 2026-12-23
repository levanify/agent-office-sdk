# DO-27 · Repeating Word watermarks

W05 and CMD-DOCUMENT-SET-HEADER-FOOTER cover the command. A writer or an authorized agent uses setHeaderFooter with kind header, pages all and one section or all sections. Existing arrays and null retain their replacement semantics. A content object containing watermark instead changes only the mark. The header panel and SDK, HTTP and MCP submit the same edit.

- Text takes kind text, a single nonblank line of up to 48 characters, and opacity from 0.01 to 1 inclusive. Centre a native text box horizontally and vertically against the page. Retain editable text, including literal angle brackets.
- Image takes kind image, an upload ID in the caller's authorized file context, a nonblank description up to 200 characters and the same opacity. Keep original bytes and aspect ratio, fit inside the central two thirds of the page and use the header's own relationship. Never fetch a URL.
- A null watermark removes the managed mark only. Replace it on subsequent writes. Keep the existing header text, fields and formatting, distinct first and even headers, footers, body content and following sections that would otherwise inherit the change. Preserve unrelated drawings or refuse unsupported content atomically.
- Surface the mark in section inspection. Do not expose upload bytes or local paths. Refuse malformed or oversized input, missing assets, footers, first-only and even-only watermark requests. Apply standard file authorization, atomic revision checks, retry identity, undo and redo to the whole edit. A refusal leaves the previous document and revision intact.

Check page-relative centred anchors, behind-text placement without wrapping, opacity and media bindings both in exported DOCX and after reopening. Check repeated preview painting behind the body, replacement and removal, history, service parity, denied access and the editor. Work per distinct section header, never one copy per physical page. Measure large document costs separately. Native Word appearance, interoperability and release qualification require independent evidence.

## Focused evidence at dd80a7fcd

The section and header cases at e391f09af stopped on the old array-only contract. Those errors are diagnostic history. The isolated assertion failures at 1adfeb218 cover missing discovery fields and the missing editor control. The revised product passed 17 focused cases including four files of layout regressions, the existing header and edit checks, two client cases and a browser case. The two claims share 39 measured results. The image was a synthetic PNG.

Headers with tables, other drawings, tracked content or references outside the managed mark return a refusal. This preserves the original header. Rich header composition, independent inspection of the written package, picture selection through the browser, native Word rendering and performance qualification remain open.

## DO-27 · Letterheads with tables and embedded pictures

When a header already contains a table, page field or embedded picture, changing the mark must retain each unrelated item and its formatting. Reuse the original media bytes. An image reference in the copied header must resolve from that header to the correct internal image. Preserve each picture's description and give its copy a separate drawing identity. Anchor the mark in the first top-level paragraph, adding one if necessary. Leave every table cell untouched. A missing, external or unrecognized image relationship must produce an atomic refusal. Continue refusing tracked content or unsupported graphical objects that cannot be copied faithfully.

Verify a title table, a logo and a page field through replacement, removal, native package inspection and reopening. In the browser choose a PNG through Picture watermark, inspect the new mark after reload and remove it. The file must remain editable. Check original and marked media separately so an accidental replacement cannot appear to pass.

## DO-27 · Imported artwork and ambiguous marks

An imported floating picture may share a name with a watermark. An image in front of the page is never a background mark. Replacing the background must retain its bytes, description and placement. A run with extra drawings cannot be removed as a single watermark. Refuse an ambiguous mixed run atomically if its other content cannot be retained. An ordinary picture with an external or broken image reference must also cause an atomic refusal. Compare the saved state before and after refusal. Verify the drawings in a freshly exported DOCX after reopening.
