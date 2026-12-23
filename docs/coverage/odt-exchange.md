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

## Evidence

At 5f8c42101 all six cases failed: ODT names were refused as damaged
Word files, and the refusals did not say ODT. An earlier local version
of the same cases also failed. Its two edits lacked required fields, so
strict server types refused the test. The corrected cases were run
again on the original implementation before they were committed.

The product commit passed all six cases. The ODS cases still pass on
the shared OpenDocument package reader.

A local comparison converted 673 distinct DOCX files from the retained
reference projects to ODT and read them back. 22 were refused before
conversion and 11 restrict editing. Of the other 640, 615 kept equal
text, runs, links, notes, labels, styles, tables, page size, header and
footer. The comparison ignores header distance, private bullet signs,
page breaks inside cells and the name of a missing style. The other 25
differ in borders that ODF lacks, spelled or legal numbers, irregular
rows, an empty document's first paragraph and duplicate style names.

The macOS text converter opened all 640 ODT files without an error. In
608 it returned every word. The sampled others join a note number to a
word. No native LibreOffice or Word opening was run.

One paragraph with many runs exposed a scan of the whole paragraph for
every run. It made the clean copy, not the ODT reader, slow: 5,000 runs
took 1.5 seconds, 10,000 took 8.7 and 20,000 took over 50 for each
output. The case at 96db7ba30 exceeded its five second limit with 7.6.
The named style is now read once per paragraph. 2,000, 4,000, 8,000 and
16,000 runs then read in 0.05 to 0.24 seconds, and each output took
0.04 to 0.41. Existing clean DOCX copies used the same scan.

A document with 60,000 distinct links still takes about 20 seconds to
export. These observations on a busy machine are not performance
qualification.

## Open

- LibreOffice and Word opening, tab positions relative to indents.
- Character style names on export, separate first and even headers,
  later page styles, text boxes in place, drawings and equations.
- Document title and author properties.
- Service, agent, download and editor surfaces.
