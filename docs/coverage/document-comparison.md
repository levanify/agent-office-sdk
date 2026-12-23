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

An agent or person cannot reach this through fetch yet. That needs a
second file and a category in the shared fetch contract, with access
checked on both files, and a two-page view in the app.

## Checked on a371a8d1318a660f71250c9a5c6eee16ee07df5a

Three cases failed on a missing entry before the implementation and pass
now, with types, lint and formatting. The Word suite passed, except for
the older case that finds no editor control for the drawing command. A
single local run compared two documents of 2,000 paragraphs, 400 of them
changed, in 108 ms. That is an observation, not a performance check.
