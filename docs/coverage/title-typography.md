# SL-10 · Edit a title with several styles

D07, CMD-DECK-SET-TEXT and CMD-DECK-SET-TEXT-STYLE cover edits to a shape or an individual table cell through the editor and the existing typed edit contract. Keep the current schemas, examples and single-character insertion behavior.

When a plain replacement covers several text runs, map the styles of corresponding words and spaces to the new text. Retain internal boundaries proportionally when the words change length or no longer correspond. Advance a cut through a combined sign to its end. A single sign therefore gets the first selected style. Keep the exact run properties from an imported presentation, including unfamiliar settings. Never manufacture fields. Keep the existing consent for removing linked numbers, keep links outside the selection intact and preserve explicit edits to styled pieces.

With the same paragraph count the replacement should retain each corresponding paragraph's settings, including alignment, spacing and indentation. Leave unselected text and notes intact. Undo restores the original runs, redo restores the replacement. Repeat after PPTX export and reopen.

Inspect direct run formatting with an object fetch of “Text format of Slide 1/Title 1” or a named table cell. Page through individual runs using the normal fetch limit. Return their paragraph, text and UTF-16 selection boundaries with public formatting values and paragraph settings. Omit inherited values and private data such as relationship targets and XML. Respect the visible deck and reject unresolved targets.

Exercise the real editor, installed client, HTTP and MCP, including discovery, persistent reads, permissions, retries and peer edits. Track independent Office opening and saving, performance and release qualification separately.

## Development evidence

Revision 0c9f630f failed three new D07 assertions. The reopened file contained one run for “FY25 Europe” and one for “👩‍💻Q”, losing the style boundary in each. The reader rejected the formatting query. Revision 592f8cfb preserves corresponding words and each selected paragraph, advancing cuts past combined signs. It exposes direct styles by run, including empty paragraphs, hard line breaks and fields. The original single-character case still receives the first style.

On a3a82bf1 the focused checks passed 111 tests in 25 files with 1,766 assertions. They include speaker notes, linked cells, the existing history display, files returned from other programs and the three original failures. The editor applies underline, replaces a selection, undoes, redoes and reopens the title. The initial browser test assumed reload always cleared the selection. The final case permits the saved title or slide selection and checks the exact slide text and exported properties. Other cases verify imported kerning, styles beside a hyperlink and linked number, and full and clean PPTX copies of a styled table cell. Both copies passed package checks. Strict engine, browser and server types, lint and formatting passed.

Ninety observed comparisons across the offline installed client, HTTP and MCP cover both commands, reader output, access, stale edits, retry, restart, failed batches, undo across peer notes and competing formatting changes. The five affected slide reader groups also passed 423 comparisons on this build. The shared fetch operation descriptor and history binding are coordinated separately.

Direct formatting leaves inherited values implicit. When the number of paragraphs changes, newly split lines continue to use the starting paragraph style. The client measurements are functional comparisons. Native PowerPoint verification, performance measurements and coordinated qualification remain open.
