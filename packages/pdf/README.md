# @office/pdf

**PDF editing is in preview.** Preview means you can use it now, but it may change without our compatibility promise. Do not keep important files in it yet.

Known limits: in our check of 400 ordinary PDFs, all opened and their first page was displayed, and 48 of 50 trial changes to a line of text worked. Scanned pages have no text to edit. Text in Chinese, Thai, Hindi, Hebrew and some other scripts can often not be changed. Changing a signed PDF makes its signature invalid. Watermarks, page numbers, Bates numbers and layers work only in simple PDFs.

Exporting a sheet, document or deck to PDF is part of version 1 and is not a preview.

Call `openPdf(bytes)` with a PDF byte array and check for a refusal before using the reader. Optional font faces supply text metrics. Pass the engine from `loadPdfium` as the last argument to open PDFs from other software. Inspect `pdf.edits` for supported operations, input schemas, examples and required roles. Use the file revision when requesting an edit.
