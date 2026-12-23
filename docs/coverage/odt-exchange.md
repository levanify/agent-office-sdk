# DO-70 · OpenDocument text exchange

Import a document named with the ODT extension through
documents.importOffice. Write ODT through exportAs('odt') on the
document session. DOCX stays the default Office file.

## Import

Accept a ZIP package whose media type, manifest and text body agree.
Resolve XML names by namespace URI. Translate into the document model
used for DOCX, so every edit, undo, snapshot and DOCX export applies.

- Named paragraph and character styles with their parents and display
  names. Map Standard, headings, Title and Subtitle to the matching
  document styles. Automatic styles become direct formatting.
- Headings, paragraphs, nested spans, tabs, repeated spaces and line
  breaks. Collapse source white space as OpenDocument requires.
- Numbered and bulleted lists up to nine levels, with number format,
  prefix, suffix, displayed levels, first number, continued numbering
  and unnumbered item paragraphs.
- Web, mail and in-document links, bookmarks, page and page count
  fields, footnotes and endnotes.
- Tables with repeated columns and rows, column widths, heading rows,
  column and row spans, cell fill, border and nested tables.
- Page breaks before and after a paragraph, page size, margins, header
  and footer of the first page style.
- PNG, JPEG and GIF pictures stored in the package.

## Hostile and restricted input

Never fetch a linked picture, section, template, object or script. A
picture target must be a stored package part. Keep the text of an
unsafe link and drop its target. Refuse a wrong media type or manifest,
encrypted or signed packages, protected or hidden sections, hidden
text fields, invalid spans or repeats, and structural overflow.

| Limit | Value |
| --- | --- |
| content.xml, styles.xml | 24,000,000 and 8,000,000 bytes |
| Nested elements | 128 |
| Nested tables | 32 |
| Paragraphs, tables and cells together | 200,000 |
| Table columns | 63 |
| Characters | 12,000,000 |
| Stored picture bytes | 100,000,000 |

Report omitted content by kind once: comments, drawings, embedded
objects, forms, equations, unsupported or linked pictures and scripts.
Tracked changes are read as accepted, with a note.

## Export

Write from the clean copy, so comments, removed tracked text and
sources never leave. Emit named styles, automatic styles, list styles,
tables with covered cells, notes, stored pictures, page layout, header
and footer. Refuse documents whose Word settings enforce an editing
restriction, because the copy would drop it. Refuse oversized output.
Report every simplification. The same document must give equal bytes.

## Acceptance

Edit a styled ODT paragraph and verify the reopened list and table
structure, page break and nested table. Read the exported parts
independently of the importer. Native LibreOffice or Word opening,
service, agent and editor surfaces, and performance stay separate.
