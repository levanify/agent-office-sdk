# PD-06 and CMD-PDF-SET-LINK-TARGET

## Existing internal page links

Expose the registered `setLinkTarget` editor command through the shared PDF provider without changing its draft schema or example. Accept the existing link ID, one-based destination page and revision. Validate the revision against the trusted service base, then resolve the destination to a stable page identity within the current batch. Preserve the source annotation ID and raw PDF rectangle across insertion, undo, redo and restart. Refuse missing IDs, invalid destinations, mismatched revisions and conflicting writes without partially applying a batch. Reject executable actions throughout.

A reader can inspect link targets using an object fetch with place `pdf.links 1` for the first page. The response includes the annotation ID, source page and dimensions, one-based target and clickable bounds in displayed points from the upper left. Restrict the hit region to the current crop and omit invisible links. Account for rotation and UserUnit. Bound results and use the existing continuation and revision checks. Do not expose PDF bytes in the browser snapshot.

The editor and viewer can activate the indicated area or focus a page link and use the keyboard to navigate. Reuse the existing history. Allow authorized editors to change a destination, then undo and redo it. Keep the links synchronized between two readers. Exercise installed client, HTTP, MCP and the PDF-enabled host worker with a hand-written imported document. Verify physical annotation and page references independently of the SDK reopen, including the unchanged original. Keep native and performance qualification separate.

Creation, named destinations and passive web addresses need a separate command because the existing command exclusively retargets imported page links. This first unit covers only existing internal targets.

## Focused internal destination verification

At `d7272576` the installed and HTTP service cases expected a discoverable operation and received a refusal. The browser host refused to start with an unavailable synthetic announcement. An intermediate run then exposed an unsupported tuple form in the service reply validator. The new reply uses four nonnegative coordinates with positive extents and the editor checks their individual positions.

At `25607d1cde18daf4d4d3e5a2f6de2852cfed32f1`, 81 engine tests, 20 service tests and ten browser tests passed with 1,582 assertions. The installed client, HTTP and MCP each matched 28 link observations. The selected page had a rotated crop and double units, one fully visible region, a clipped region and a third one outside the crop. The two browser roles used a pointer and keyboard on a live host with PDF worker support. Service cases checked rollback, permissions, stale revisions, the saved annotation and destination, insertion, restart, undo and redo.

The server and browser projects, 363 engine files, lint and formatting passed. All 23 source and test bindings matched. Eighteen mapped roadmap histories and ACTION-SESSION passed. Combined fixture handling, original command histories, separate command registration and the manifest type correction remain with integration. Native readers, performance, release qualification and the other PD-06 targets are separate work.
