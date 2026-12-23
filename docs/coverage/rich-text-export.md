# DO-71 · Rich text and HTML copies

Write RTF through exportAs('rtf') and HTML through exportAs('html') on
the document session. Both are copies for transfer. Neither format is
imported. Clipboard HTML keeps its own path.

Both start from the clean copy, so comments, removed tracked text and
sources never leave. Refuse documents whose Word settings enforce an
editing restriction, because the copies would drop it.

## Shared structure

Keep headings, named paragraph styles, alignment, indents, spacing,
font, size, bold, italic, underline, strikethrough, colour, highlight,
superscript, subscript and capitals. Keep numbered and bulleted lists
with level, number format and first number. Keep web, mail, telephone
and in-document links, tables with spans and nesting, page breaks,
footnotes and stored PNG, JPEG and GIF pictures.

Report each kind of loss once in notes. Name drawings, charts,
equations, embedded objects, unsupported picture types, headers and
footers in HTML, text columns and approximate page layout. Omit hidden
text and say so. Refuse output above 64,000,000 bytes.

## RTF

Write 7-bit RTF with font, colour, style and list tables. Encode every
character outside printable ASCII as a signed 16-bit Unicode escape.
Escape braces and backslashes, including inside field instructions.
RTF has no GIF form, so store the first frame of a GIF picture as PNG.
Report a GIF that cannot be read.

## HTML

Write one UTF-8 page that works offline. Package pictures inside it as
data addresses. Write nested ol and ul elements, not typed numbers.
Escape all text and attributes. Include no script, no event handler,
no remote font and no remote request. A content policy blocks loading
anything else. Only links that the document may open become anchors.

## Acceptance

Transfer styled lists and hyperlinks through both formats with loss
reporting. Check literal markup in text and link targets, wide
characters, nested and merged tables, numbered lists that start after
one, and equal bytes for repeated copies. Opening in Word or a browser,
service, agent and editor surfaces, and performance stay separate.

## Evidence

At 3e5581439 all five cases failed because an RTF or HTML request
returned an ODT package. The product commit passed all five. The RTF
cases use a separate reader that rejects unbalanced groups. It decodes
Unicode escapes, fields, rows and pictures.

A local comparison wrote 640 distinct DOCX files from the retained
reference projects as RTF and HTML. 11 more restrict editing and were
refused. The separate reader found equal words in all 640 RTF files.
The macOS text converter opened every RTF and HTML file without an
error. It returned every word from 639 RTF and 597 HTML files. The RTF
exception is plain text in a symbol font. The sampled HTML exceptions
join a note number to a word or show capitals.

The macOS preview drew the HTML fixture with its list numbers, merged
heading, nested table, picture and note. The macOS reader splits an RTF
table after a nested row, because it skips the standard nested row
properties. No Word opening was run.

## Open

- Word and browser opening beyond the macOS preview.
- Different cell padding within one RTF row.
- Table indents, spelling language in RTF, and character style names.
- Headers and footers of later sections.
- A cut for hosts without a picture painter.

## Headers, footers and title

RTF keeps the first page and even page variants of the header and
footer. It turns on facing pages only when the document does, and the
title page only when the document does. The document title goes into the
information group. No author goes with it.

HTML has one page. Put the header above the text and the footer after
the notes, inside header and footer elements. When the first page has
its own header, use that one. Take the usual footer. Keep page numbers
as the stored text. Say that they appear once, and say when other
variants were left out. Leave out an empty region.

## Nothing lost without a note

These rules hold for ODT, RTF and HTML copies.

A cropped picture shows its cropped part. The host cuts it, as it does
for clean Word copies. A host that cannot cut leaves the place empty and
says so. Never write the part that was cropped away.

Keep the text of text boxes after the paragraph that holds them. Keep
every picture of a group, stored pictures of older Word drawings, the
link of a picture and the font of a symbol.

Everything else in the text, headers, footers, notes or used styles that
a copy cannot carry is named once in the notes. This covers text
effects, phonetic guides, form fields, fields that no longer update,
frames, borders between paragraphs, page borders, page colour, line
numbers, page and note numbering, note marks, floating, indented or
right-to-left tables, turned cell text, diagonal cell lines, picture
frames and effects, embedded objects and inserted files. A full copy
also names accepted changes, hidden text, macros and embedded fonts. A
clean copy does not, because its reader may not know that they exist.

Kerning, ligatures, hyphenation, line grids and similar fine layout stay
under the general note that layout is approximate.

All four cases of copy-losses.test.ts failed first: the cropped picture
was a blank one, the text box was missing and no note named the losses.
A local comparison then looked for every word of 639 DOCX files in their
ODT copies. 627 kept all of them. Eleven miss only headers or footers of
later sections, and one misses a phonetic guide. The notes name both.
