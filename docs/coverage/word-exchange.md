# DO-67, DO-68 and DO-69 · Word files in and out

## DO-67 · DOCX exchange

Import, edit and export exist. The added case proves them over the installed
SDK, HTTP and MCP with a document that has two sections, a header, a merged
table, Roman step numbers, a web link, a reference field, tracked changes and
a part of an unknown vendor.

- After one word edit, every `word/` part except the main one comes back byte
  for byte. The relationships of the main part are the same, in any order.
- In the main part only the edited words differ. An edited part is written
  again as XML. An empty element that came as a pair of tags leaves as one tag,
  and the mark that keeps spaces stays only where words start or end with one.
  The fixture is written that way, as Word writes its files.
- Importing the export as a new file gives the same text.
- A retry of the edit changes nothing more. A viewer gets a clean copy with
  the sections and merged cells, without tracked words or names. An outsider
  gets nothing.

The service adds a property with its own file identity to the package. This is
how a returned file finds its original.

Reopening in Word stays open. Public files that other programs wrote were
opened and written back in the audit.

## DO-68 · DOC reader

A Word 97–2003 `.doc` file opens as an ordinary document. The reader turns it
into the same parts as a DOCX, so every read, edit, page and export works on
it. The original file is never changed. An export gives DOCX.

Kept: paragraphs with styles, fonts, colours, alignment, spacing, indents,
borders, shading and tabs. Lists with their number formats and start values.
Tables with merged cells, header rows and inner tables. Sections with page
size, margins, columns, headers and footers. Footnotes, endnotes, comments
with author and date, bookmarks, fields, tracked words, pictures and text
boxes.

The answer to an import names everything that was left out, such as macros,
embedded objects, WordArt or drawn shapes without a counterpart.

A `.doc` file is untrusted input.

- The storage has bounds on entries, chains and sizes. A chain that loops or
  leaves the file is refused.
- Every table, page and property is read inside its own bounds. A damaged
  property ends its list and never reads past it.
- Files are at most 32 MB, 250,000 paragraphs and 64 MB for one unpacked
  picture. Table and text box nesting end at a fixed depth.
- Files with a password and files from Word 95 or earlier are refused with
  advice. Macros and embedded programs are never run or kept.

The reader follows the published [MS-DOC], [MS-ODRAW] and [MS-CFB] formats.
The tests build their own file by hand and do not use the writer. A local run
also opens public files that Word, LibreOffice and `textutil` wrote. Those
files stay outside the repository.

## Copies in other formats

A person who may read a document can download it as ODT, RTF, HTML or as a
Word 97–2003 file (DOC). The menu, the installed SDK, HTTP and MCP all use the
one download action.

- A copy holds the whole document. A request with `place` is refused.
- A reader without edit rights gets a clean copy, without comments, tracked
  words or their authors, exactly as with DOCX.
- ODT, RTF and HTML copies never hold comments or tracked words. An editor is
  told so when the document has comments.
- A document that restricts editing is refused, because no copy could keep
  that restriction.
- A document with linked numbers that are not current is refused until they
  are checked, as with an ODS or XLS copy.
- The answer names what the format cannot hold.

## DO-69 · DOC writer

The DOC copy is made from the same parts as the DOCX export. It keeps
paragraph and character styles with their fonts, colours, alignment, spacing,
indents, borders, shading and tabs. It keeps lists with number formats and
start values, tables with merged cells, header rows, cell margins, borders and
inner tables, and sections with page size, margins, columns, headers and
footers. Footnotes, endnotes, comments with author, date and range, tracked
words, bookmarks, fields, links, and PNG, JPEG, BMP, TIFF, EMF and WMF
pictures with crop and description stay too. The first frame of a GIF picture
stays as PNG. Title, subject, author, keywords, description, last editor and
dates stay in the file details.

These parts have no place in the DOC copy, and the answer names each one that
the document has:

- Text boxes and floating pictures move into the text.
- Charts and drawn shapes leave only their description.
- Equations stay as text without structure.
- Content controls and form settings leave their words.
- A table row has at most 63 cells.
- Which comment answers another, and which are resolved, is lost.
- WebP and SVG pictures leave their description.

The same document always gives the same bytes. Word itself has not opened
these files yet. LibreOffice and `textutil` open them in a local run.
