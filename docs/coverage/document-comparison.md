# DO-61 · Compare two separate documents

Revision comparison follows permanent paragraph IDs. Two documents that
were written separately share none, so it reports everything as removed
and added again. Add documents.compare for a left and a right document.
It reads both and changes neither.

Pair paragraphs and tables by their words and neighbors, never by a
stored ID, because templates can repeat one. Report three categories
separately, and let the caller ask for any of them.

- words reports inserted, removed, moved and changed content, including
  table rows and cells, notes, headers and footers.
- formatting reports resolved paragraph and text properties over the
  words both sides share. Name each property with its left and right
  value, including cell shading and borders. A different style ID with
  the same resolved look is no difference, and neither is a proofing
  language or a font for a script that the words do not use.
- layout reports paper size, margins, header and footer distance and
  columns of the paired sections.

Give the place on each side, so that a person can open both pages. Mark
a pairing that could also have been another one as uncertain. List the
places whose pictures, charts, drawings or equations were not compared,
instead of saying that nothing changed. Comments and document properties
are outside the comparison.

## Show the differences as tracked changes

documents.trackComparison makes a third document from the same two. It
starts from the right one, so accepting every change gives the words and
the look of the right document, and rejecting every change gives the
words of the left one. Word and our own review can settle each change
alone. The person who compares is the author.

- Words that changed inside a paragraph are a deletion and an insertion
  of those words only. A paragraph whose fields changed is replaced as a
  whole, because half a field cannot be rejected.
- Paragraphs, tables and table rows on one side only are tracked as
  removed or added. A moved paragraph is a deletion and an insertion. A
  table with other columns is replaced as a whole.
- Headers, footers and notes that both documents have are compared too.
  A header or footer that only the right one has is tracked as added.
- The last paragraph mark of the body, a header, a footer, a note or a
  cell is never tracked, because Word cannot remove it. The paragraph
  before it carries the change instead.
- Changes that were still tracked in either document are accepted first,
  as Word does.

A tracked change cannot hold everything, and notes say what is missing:
differences of formatting and layout follow the right document, and
pictures, charts, equations, notes and headers that only the left one
has are left out.

## For every client

fetch with what "comparison" takes the second file in comparedWith, and
categories to choose from. The first file is the left one. It needs the
editor role on both files, like the comparison of versions, and reads
the current state of each. The reply names the version of both.

create with comparedWith makes the tracked document as a new file: from
is the left document and comparedWith the right one. It also needs the
editor role on both. Only the person who makes it can open it at first,
as with any copy. In the app, a document menu entry opens a choice of
the second document and goes to the result, where the usual review of
tracked changes accepts or rejects them.

## Checked on a371a8d1318a660f71250c9a5c6eee16ee07df5a

Three cases failed on a missing entry before the implementation and pass
now, with types, lint and formatting. The Word suite passed, except for
the older case that finds no editor control for the drawing command. A
single local run compared two documents of 2,000 paragraphs, 400 of them
changed, in 108 ms. That is an observation, not a performance check.
