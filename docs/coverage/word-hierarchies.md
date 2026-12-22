# DO-40 · W01 and W08 · Editable Word hierarchies

Users need to show saved SmartArt and change its hierarchy without rebuilding each shape. Keep the native points and parent links separate from the layout. Place new diagrams inline in a paragraph. Use the same semantic hierarchy as Decks. Preserve its command, existing native behavior, checks and receipts.

## Command

Expose `diagram` in the document editor and through the edit action. For creation, supply a paragraph address or stable ID, a width and height of 36 to 1,584 points, an orientation of down or right and one to 128 nodes. Each has an independent positive integer ID through one million, a parent ID or null, and one to 500 characters of nonblank text. Order siblings by their position in the input. Refuse content outside the paragraph column or page.

Target an existing diagram by its picture address or ID. Add a node at an optional sibling index, move a subtree to a parent and zero-based position after removal, promote a child to follow its parent, demote under the previous sibling, rename a node, remove its subtree or change the orientation. Preserve other IDs. Refuse missing or duplicate IDs, cycles, invalid positions, a final empty graph, unsupported imports and edits to locked diagrams. Keep navigation and ordinary edits of adjacent paragraphs separate. Return the ordered hierarchy on targeted object reads under `diagram`, respecting visibility and dated replies.

## Persistence and verification

Emit native Word relationships to diagram data, layout, style, colours and a stored DrawingML group. Authoritative points and parent edges must agree with sibling order. Reflow the group and all affected edges after each edit. Read the actual stored group for supported and foreign layouts, disclose approximate rendering and preserve imported parts on unrelated edits. Remove orphaned drawing parts from filtered copies when the owning paragraph or diagram is hidden. Remap drawing references together with their relationship IDs. Report missing drawings without inventing a model. Reject unsafe rewrites of foreign templates.

Check real package relationships, point and edge IDs, painted labels and shape positions. Change descendants, switch layout, save and reopen, undo and redo. Verify that validation failures leave the file unchanged. Exercise concurrent changes, access, idempotence, browser controls and separate client observations on the installed SDK, HTTP and MCP. Verify both document and deck formats. Native Word and PowerPoint checks, host announcement and performance qualification remain separate.
