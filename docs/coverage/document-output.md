# DO-72 and DO-73 · Printed pages and standalone PDF files

A person or an agent takes a PDF of a document with `download`. The same
drawing instructions paint the editor, the picture and the PDF, so page
breaks come from the document and the stand-in fonts, never from a
printer. Sending the file to a printer stays with the PDF viewer.

## DO-72 · Page selection

`place` already names one page, such as `page 2`. Extend it to `pages`
followed by page numbers and ascending ranges, such as `pages 2-4, 6`.

- Print in the order asked. `pages 4, 2-3` gives page 4 first.
- Count pages from one through the last drawn page. A printed label in a
  footer, a roman numeral for example, does not change this count.
- Keep the text, line endings, headers, footers and page labels that each
  page has in the whole document. A selection never lays the text out again.
- Refuse a page past the end, page zero, a descending range, a page named
  twice and text that is no selection. Produce no file then.
- Apply the same role, revision, draft and clean copy rules as the whole
  PDF. A viewer cannot reach a page of an older version by asking for it.
- In the editor, `Pages as PDF` in Download asks for the pages and shows
  the refusal beside the field.

## DO-73 · Links and contents inside the PDF

The PDF already holds selectable words, only the fonts it uses, web links
and a list of its pages. Add the destinations inside the document.

- A link to a bookmark, a `HYPERLINK` field with `\l`, and `REF`,
  `PAGEREF` and `NOTEREF` fields with `\h` jump to the bookmarked words.
  This includes the entries of a table of contents.
- A `HYPERLINK` field with a web address opens like a linked word. An
  address that may not be opened stays plain text.
- When the document has headings, the bookmarks panel of the PDF lists
  them by level and opens the page and the height of each one. A document
  without headings keeps the list of pages.
- In a selection of pages, leave out headings and link targets that lie on
  a page that is not there. A link without its target is plain text.
- Write a bookmark name into the PDF only if a drawn link uses it. Never
  write the name of an unused bookmark, hidden words or a comment.

## Acceptance

Read the PDF with Poppler, which shares no code with the painter. Compare
the words, their positions and the order of pages with the whole PDF, the
target page of each link and the levels of the contents. Verify over the
installed SDK, HTTP and MCP that a viewer gets the same pages, that an
outsider gets nothing and that a refused selection leaves no file.

The page breaks of Word itself need a native comparison, which stays open
under W04. So does printing on paper.

## Evidence

The first failure of the link case, at `9e5df3d6`, used a reader that took
links from Poppler HTML. That reader returned no link for these files with any
product code. The reader was replaced at `495f21e5` by one that takes link
annotations from the file and words from Poppler. The case then failed in the
same way before the product change and passed after it.

The selected pages, client and browser cases pass. Word, Acrobat and a real
printer were not used.
