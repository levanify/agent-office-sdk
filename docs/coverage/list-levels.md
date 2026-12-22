# DO-12 · Numbering across interruptions

## Editing

Use the existing document list template and paragraph commands. In the Paragraph panel show the selected list level from 1 to 9 and let an editor change it. Offer a choice of previous numbered items by visible number and text, including on a plain body paragraph below intervening prose. Continue at the chosen item's depth. Use the chosen paragraph ID even when closer list items belong to a different depth. Offer an explicit integer restart from 0 to 32,767 and reject invalid values without modifying the document.

Number Start and Nested together, indent Nested from 2. to 1.1, leave an unnumbered Aside in place, and continue Return from Start across a page break. Return becomes 2. at level one. Restart there at 7, then undo the restart. A move to another page must leave each numbering target and its paragraph text intact. Preserve the existing paragraph border, shading and page-flow controls.

## Agent acceptance

Use the installed client and authenticated HTTP and MCP sessions to discover document.setList, set a nested level, continue two paragraphs and retry the edit. Inspect visible list numbers, text and ID identity after each change. Reject a conflicting template and continuation together without changing the revision. An unauthorized write must be refused, and an unrelated session must learn nothing. Check the suffix independently after restart and undo. Keep live browser and transport evidence separate from the existing DOCX round trip, desktop Word and quiet measurements.
