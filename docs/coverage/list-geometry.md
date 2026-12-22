# SL-11 and SL-12 · Paragraph placement and numbered lists

D07 and CMD-DECK-SET-PARAGRAPH-STYLE retain the public paragraph style operation and examples. Expose hanging indent, paragraph indent, point spacing, alignment and list numbering in the editor. Read back the current positions in points. Changing one selection must leave other paragraphs and shape geometry intact. Verify the glyph positions in local coordinates before and after moving the shape, rendering again from an exported presentation.

CMD-DECK-MOVE-PARAGRAPHS moves a consecutive block to a final one-based position in a shape or a table cell. Keep paragraph properties, native runs, links, fields, and formatting attached, even with duplicate text. Reject discontinuous, repeated, missing, unchanged or out-of-bounds ranges. Reject a move that would retarget an imported character or paragraph animation. Verify undo, retry, peer edits, conflict review, persistence, roles, and tenant isolation through the installed SDK, HTTP and MCP.

Read direct paragraph formatting through the existing Text format object address. Report the inherited level, indentation and numbered or bulleted marker as displayed separately. Preserve inheritance through template changes, list level changes and reordering. Verify a numbered list with nested items, including the first marker after returning to a shallower level. Test moving a selected paragraph and opening the saved result in the editor.

Native Office comparison, independent timings, shared registry checks and final qualification remain separate.

## Evidence and open gates

On 21d22d54 a returned template lost the inherited numeric and alphabetic markers in the reader. Moving a valid block was refused. Revision 820a7c97 uses the renderer's list counter and layers for inspection. The edit reorders the original paragraph elements within one resolved shape or cell. Invalid ranges leave every paragraph intact. An imported shape with a character or paragraph animation target is refused conservatively because the animation uses offsets. The replay trial at ea246968 checks undo and a second file.

On 257651ac the editor saved the right order but kept downward movement disabled after lifting the last item. The compiled panel cached the old selection by writer identity. Revision 4b6138e9 subscribes to the current movement boundaries. The unchanged browser case now passes through a second move, undo, redo and reopening. It checks a 22-point hanging indent, 29-point fixed spacing and 7 points after the item.

The measured build 09cb8c7f passed 204 cases in 29 files with 2,742 assertions and the affected engine, browser and server type, lint and formatting checks. Full and clean PPTX copies reopened with the expected 31-point separation of marker and text, 14-point offset between levels and 35-point line advance. A second fixture checks duplicate phrases, a hyperlink, a linked number and adjacent table cells. The editor and both client groups used separate disposable databases, each closed successfully.

The installed client, HTTP and MCP produced 102 matching observations for movement and formatting. The six prior reader groups produced 513 matches. The new command needs central inventory reconciliation. Native PowerPoint confirmation, performance sampling and combined qualification remain open.
