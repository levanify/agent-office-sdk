# Document inspection and proofing

This specification serves DO-03, DO-04, DO-05, DO-07, DO-08, DO-09, DO-17, DO-18, DO-19, DO-20, DO-21, DO-22 and DO-24. An agent that changes the look of a document must be able to read the same settings before and after its change, in the words that the command uses, without downloading the file.

## Paragraphs

An object read of a body paragraph returns `documentParagraph`. Resolve the named style, the document defaults and the direct settings, so that the answer says what the reader sees. Always give the alignment, indent, first line, space before, space after and line spacing. A hanging first line is negative. Points are the unit. A fixed line height gives its points and says whether it is only the least height.

Give the named style, the right indent, tab stops with alignment and leader, background, the lines above, below, left, right and between, and the direction only when they are there. Give `keepWithNext`, `keepLinesTogether` and `startOnNewPage` only when they are on, and `widowControl` only when it is off. An answer in the dated display of 19 December 2026 does not change.

## Sections

An object read of `Page setup of section 2` returns one object with `documentSection`. It gives the paper, direction, margins, binding space, mirroring, every column with its width and the space after it, the rule between columns, where the section begins, how its pages are numbered and every running head that its pages show. Each running head gives its kind, its pages, its text and whether it comes from the section before. A place inside a section means that section. Viewers may read it, because all of it is on the page. A place that does not exist is refused as invalid.

## Counts

An object read of `Word count of Document`, `Word count of Document with notes` or `Word count of` any paragraph, words, table, cell or heading returns one object with `wordCount`. A heading means everything under it. Count words with the word boundaries of Unicode, and characters as a reader sees them. Never count deleted suggestions or the sign that stands for a drawing. The local read that takes a selection keeps its answer.

## Proofing

An object read of `Proofing en-US of` or `Proofing en-GB of` the document, a heading or a paragraph returns one object for each suggestion. Its `id` is the stable address of the words together with a mark of the paragraph. Its text is a record with the language, kind, original, replacement and offsets. Use the word rules that Decks use. Skip words in another language, words without proofing, links, fields, controls, hidden text and proposed insertions or deletions. Accept a suggestion with `setText` at that address. A suggestion whose paragraph has changed since is refused and changes nothing. Only editors and owners may ask. Nothing leaves the file for a service.

The editor offers the same suggestions in the Find panel. The person picks a language and the whole document or this paragraph, ignores or picks suggestions, and applies them as one change that can be undone. When the document changes, the list is withdrawn until it is asked for again.

## Columns of different widths and tab stops

DO-20 needs a narrow column beside a wide one. The columns of a section take a count, or a list of two to eight columns with the width of each and the space after it, in points. The space after the last column is not kept. Refuse a list that does not fit between the margins, and a list given together with one space for all of them. A later count or space makes the columns equal again. Undo, redo and DOCX keep every width.

The page panel says whether the columns have the same width. When they do not, it gives each width and the space after it. A change of one column takes the room from its neighbour, so that the section stays as wide as it was.

DO-09 needs tab stops that a person can place. The paragraph panel lists the stops of the paragraph with their position, alignment and leader. The person adds, changes or removes a stop, and removing a stop that comes from a style clears it for this paragraph only. Two stops may not stand at the same place.

## Running heads that follow the section before

DO-21 needs a section to give up its own header or footer and show the one of the section before it again. The content `"previous"` does this for the chosen pages of one section. A later section that followed the changed one keeps what its readers saw. Refuse the first section and a request for all sections, because nothing stands before them. Undo, redo and DOCX keep the link. The header panel says when a header comes from the section before, and offers the link when it does not.

## Shared rules

Permissions, tenants, revisions, retry and conflicts follow the read and edit actions. Reading changes nothing and needs no new command. Follow the page limit of a read and continue with `after`.
