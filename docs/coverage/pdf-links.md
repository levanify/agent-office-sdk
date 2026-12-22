# PD-06 and CMD-PDF-SET-LINK-TARGET

## Existing internal page links

Expose the registered `setLinkTarget` editor command through the shared PDF provider without changing its draft schema or example. Accept the existing link ID, one-based destination page and revision. Validate the revision against the trusted service base, then resolve the destination to a stable page identity within the current batch. Preserve the source annotation ID and raw PDF rectangle across insertion, undo, redo and restart. Refuse missing IDs, invalid destinations, mismatched revisions and conflicting writes without partially applying a batch. Reject executable actions throughout.

A reader can inspect link targets using an object fetch with place `pdf.links 1` for the first page. The response includes the annotation ID, source page and dimensions, one-based target and clickable bounds in displayed points from the upper left. Restrict the hit region to the current crop and omit invisible links. Account for rotation and UserUnit. Bound results and use the existing continuation and revision checks. Do not expose PDF bytes in the browser snapshot.

The editor and viewer can activate the indicated area or focus a page link and use the keyboard to navigate. Reuse the existing history. Allow authorized editors to change a destination, then undo and redo it. Keep the links synchronized between two readers. Exercise installed client, HTTP, MCP and the PDF-enabled host worker with a hand-written imported document. Verify physical annotation and page references independently of the SDK reopen, including the unchanged original. Keep native and performance qualification separate.

Creation, named destinations and passive web addresses need a separate command because the existing command exclusively retargets imported page links. This first unit covers only existing internal targets.
