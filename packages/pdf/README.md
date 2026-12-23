# @office/pdf

**PDF editing is in preview.** Preview means you can use it now, but it may change without our compatibility promise. Do not keep important files in it yet.

Known limits: in our check of 401 ordinary PDFs, 342 opened, and none of those could be displayed, searched or edited, because compressed page content is not supported.

Exporting a sheet, document or deck to PDF is part of version 1 and is not a preview.

Call `openPdf(bytes)` with a PDF byte array and check for a refusal before using the reader. Optional font faces supply text metrics. Inspect `pdf.edits` for supported operations, input schemas, examples and required roles. Use the file revision when requesting an edit.
