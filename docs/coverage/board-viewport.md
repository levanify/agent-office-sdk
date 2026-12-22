# BO-01 · Infinite workspace

Follow the [world coordinate contract](../coordination/units/boards/BO-01.md). A camera is private to the reader. A file stores frame coordinates, clipping, identity and parent relationships. Changing the camera must leave the file, shared revision, undo stack and every other camera untouched.

## Agent view

An authorized viewer opens the Board outline, even if it has no frames. Its notes identify board.viewport and include an executable JSON example using the existing fetch object address. The place is the literal prefix `board.viewport:` followed by one JSON object containing center with x and y, width and height in CSS pixels and zoom in pixels per world unit. The fetch limit of 2000 characters applies. Parse the camera with the public viewport rules, including finite positive dimensions, representable bounds and no extra fields. Refuse invalid syntax, the wrong read kind and malformed geometry. An inaccessible file remains undisclosed.

Return intersecting frame objects in paint order. Use the clipped visible area for intersection including boundary contact and return each entire original frame with exact world bounds, stable ID, parent and label. An empty region is a successful empty page. Keep the existing revision, permission, read marks, continuation and retry semantics. The address is a private read. An agent can change center and zoom without writing to a shared session.

Exercise discovery and use the advertised syntax through an installed typed SDK, HTTP and MCP using separate read-only viewer agents. Compare the same independent answers for two distant regions, a changed zoom, an empty region, a moved ancestor, a malformed camera and an unrelated tenant. Compare stable relationships by known frame labels and verify IDs directly within each run. Never retain service identifiers in comparison reports. Test continuation on the same view, after changing the viewport and across a real revision. The edit-only capability list cannot express a viewer read. Keep that distinction visible in the result.

## Portable geometry

Start with independently authored version 1 Board bytes containing opposite distant frames and a partially clipped child. Open with the public SDK, pan between the two regions, zoom about an off-center anchor and check that a second camera remains stationary. Verify drag at magnification, the resulting saved coordinates, complete JSON structure, stable frame identity, parent-relative placement and clipping in an independently parsed snapshot. Reopen it in another session, edit again, undo and compare the original saved bytes. Reject malformed snapshots without changing the open Board.

Export a local SVG region at each end using the actual Board renderer. Open it independently in Chrome as SVG, check transformed path bounds, labels and hit testing on both sides of the clip. Save through the native SVG document serializer and reopen in a fresh document. Check the same observations again. Retain the actual input and saved digests and typed comparison results. SVG is a view. It cannot carry a Board's editable tree, camera or revision. The independent editable check applies to the Board snapshot. No native Office camera mapping exists and no Office conversion is implied.

## Rendered travel

Run the real editor on a Board containing frames near opposite world coordinates of magnitude one trillion. Make and acknowledge an edit, then change regions, pan and zoom through editor controls. Check actual displayed position, size, culling, selection and unchanged world bounds. Keep a deterministic browser case and a separate measured run on a clean revision with quiet controls. For the measured run use two startup intervals, the existing 50 ms first picture limit and 300 more consecutive intervals. Keep actual Chrome presentation counts, both 300-frame blank controls, system load, every interval and the existing 60 Hz judge. Require zero misses for the series and each interval. Interrupted, busy or incomplete runs cannot qualify. Do not substitute synthetic intervals or a model-only benchmark.
