# SL-11 and SL-12 · Paragraph placement and numbered lists

D07 and CMD-DECK-SET-PARAGRAPH-STYLE retain the public paragraph style operation and examples. Expose hanging indent, paragraph indent, point spacing, alignment and list numbering in the editor. Read back the current positions in points. Changing one selection must leave other paragraphs and shape geometry intact. Verify the glyph positions in local coordinates before and after moving the shape, rendering again from an exported presentation.

CMD-DECK-MOVE-PARAGRAPHS moves a consecutive block to a final one-based position in a shape or a table cell. Keep paragraph properties, native runs, links, fields, and formatting attached, even with duplicate text. Reject discontinuous, repeated, missing, unchanged or out-of-bounds ranges. Reject a move that would retarget an imported character or paragraph animation. Verify undo, retry, peer edits, conflict review, persistence, roles, and tenant isolation through the installed SDK, HTTP and MCP.

Read direct paragraph formatting through the existing Text format object address. Report the inherited level, indentation and numbered or bulleted marker as displayed separately. Preserve inheritance through template changes, list level changes and reordering. Verify a numbered list with nested items, including the first marker after returning to a shallower level. Test moving a selected paragraph and opening the saved result in the editor.

Native Office comparison, independent timings, shared registry checks and final qualification remain separate.
