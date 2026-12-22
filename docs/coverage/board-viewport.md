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

## Using the read

A viewer starts with the published actions. Search for Boards with `search({ type: 'board' })` and use a returned ID in `fetch({ id })`. The default outline includes a viewer note even on an empty Board. Copy its JSON example, add the file ID and call fetch again. For another region change the center, zoom or dimensions in that address. A typed Board client can construct exactly the same request from a validated camera.

```ts
const view = viewport({ center: { x: 1e12, y: -1e12 }, width: 400, height: 200, zoom: 2 })
if (isRefusal(view)) return view
return client.act('fetch', { id, ...view.request })
```

The example is discoverable on an authorized file. The separate capabilities operation list only accepts commenter and editor mutations in the current action schema. It has no viewer-read entry. A client restricted to that list would miss this read. The ordinary fetch workflow needs no private command list. The frame provider still requires explicit host installation.

## Evidence

At `03367fca` the [provider case](evidence/bo-01-03367fca-red.json) requested two visible objects. The provider interpreted every place as a frame ID and returned deleted. The region reader validates the camera address before the single-frame lookup, intersects clipped bounds and returns the original world frames. No camera is stored with the file.

The [integration comparison](evidence/bo-01-0bacf523-integration.json) at `0bacf523` records [42 matching observations](evidence/bo-01-0bacf523-observations.json). Each surface searched for the Board and executed its example from an ordinary fetch. The same viewer actions produced the same results after a repeated read, changed zoom, cross-region pan, parent move, invalid scale, unrelated tenant read and attempts to continue after a camera or revision change. World entries list the verified frame label, parent label, x, y, width and height. The cases compare the corresponding frame IDs before normalizing the report.

The same build passed six cases with 254 assertions in the four new suites. The editable check compared every saved property to an independent version 1 fixture and checked clipping, re-edit and undo after reopening. Chrome 159.0.8154.113 independently resized and reopened both SVG documents. The [native report](evidence/bo-01-0bacf523-native.json) links [38 comparisons](evidence/bo-01-0bacf523-svg.json) for path position, dimensions, live text and clipped hit tests. No other native editor, interchange format or Office host was exercised.

The [timing trial](evidence/bo-01-8e937be6-performance.json) used clean `8e937be6`. Only the separate transport test changed before the comparison run. Chrome presented 302 frames, the first picture took 33.3 ms and [all 300 measured intervals](evidence/bo-01-8e937be6-frames.json) met the zero-drop budget. The [raw trace](evidence/bo-01-8e937be6-trace.json) retains the two controls, load, displayed geometry and saved revision. Both controls were quiet. The ordinary browser test initially counted the startup zoom pair as a region change. Fixing the expectation made the displayed positions agree at each step. The measured trial ran once after this correction.

To repeat the behavioral cases, use the frozen Bun 1.5.0 checkout, local fonts, Chrome and an isolated local test database. Use the regular repository runner with one worker. For timing use a clean revision and reserve the quiet workstation for the second command alone.

```sh
bun run test --workers=1 packages/checks/src/served/board-region.test.ts packages/checks/src/served/board-portable.test.ts packages/checks/src/server/board-clients.test.ts packages/checks/src/beside-chat/board-scroll.test.ts
bun --no-env-file --no-install packages/checks/run/board-scroll.mjs
```

The timing command creates a unique folder under `.local/factory/board-scroll/`. Preserve each trace and accept measurements only from exit zero on an unchanged build. Timing covers normal camera travel with 32 frames. It does not establish whole-product capacity, Office compatibility or release readiness.

## Integration decision

BO-01 implements a private read. A viewer can search, fetch the outline and execute its region example on each supported interface without an edit grant. The operation list describes mutations and does not grant read access. The outline works even for a new Board. The camera stays out of the snapshot, shared history and other sessions. The tested native format here is SVG for the view. Editable geometry is checked against the Board snapshot. No Office camera conversion is specified. The implementation decision covers this workflow only and remains subject to execution of the complete integrated suite.

## Finite anchors at tiny scales

A one-pixel square at the world origin and zoom `5e-309` has finite world bounds. Zoom to scale one around its center and back. The origin and original bounds must survive. For noncentral anchors, also move between scales whose reciprocals overflow but whose pixel offsets divided by scale are representable. Verify the same world anchor in both directions and on a repeated scale. Use exact binary fractions to make the independently expected centers and anchor coordinates directly comparable.

Reject a scale whose visible region overflows, a change whose distant center collapses the visible region and an invalid pixel anchor. Never mutate the starting camera. The existing ordinary-scale cases and cross-origin pan checks must still pass.

## Viewer access changes

An agent with a viewer grant discovers and reads a Board region. Keep the original read address and continuation. Confirm the same signed-in viewer loses both reads after the file grant is withdrawn. In a separate live session let the access period expire on the isolated database clock and require both requests to stop. An authorized owner can still inspect the same, unchanged frames. Use only synthetic sessions and preserve the ordinary server checks.

## Corrected zoom and viewer evidence

At `11bb2f6d` the [centered zoom](evidence/bo-01-11bb2f6d-1-red.json) and [off-center zoom](evidence/bo-01-11bb2f6d-2-red.json) both returned invalid. The rejection control for genuinely unrepresentable regions passed. Taking the reciprocal of a tiny scale before applying the anchor offset produced infinity. Multiplication by zero at the center or subtraction of two infinite reciprocals then produced an invalid center. At `ae98662a` the camera divides the anchor offsets by the two scales separately when the reciprocal difference is nonfinite. The ordinary calculation and final region checks remain in force. All eight camera cases passed with 42 assertions.

The first viewer expiry fixture moved the application clock. Authentication uses the database clock, so the session was still active. The corrected case ages the deadline of exactly one synthetic agent in the isolated test database. It verifies that the owner still sees the original Board at revision one. In the withdrawal case the viewer's open live connection closes with no_access. The agent receives not_found both for a fresh read and for its previously valid continuation. In the independent expiry case those reads both return no_session. The HTTP and MCP responses also carry status 401.

The clean `56cf5ef4c10974ad8957459c7d0d110cdf7dde32` comparison run passed eight cases with 317 assertions. The [new client report](evidence/bo-01-56cf5ef4-integration.json) binds [60 observations](evidence/bo-01-56cf5ef4-observations.json) across the installed client, HTTP and MCP. These retain every original result and add six access checks per surface. The [native SVG repeat](evidence/bo-01-56cf5ef4-native.json) reproduced [all 38 comparisons](evidence/bo-01-56cf5ef4-svg.json), including the prior input and saved digests. The [separate timing trial](evidence/bo-01-56cf5ef4-performance.json) presented all 302 frames, with a 33 ms first picture and [zero dropped frames across 300 measured intervals](evidence/bo-01-56cf5ef4-frames.json). The [trace](evidence/bo-01-56cf5ef4-trace.json) shows both idle controls and all displayed positions.

Repeat the earlier checks with the two additional files below. Keep the earlier raw results with their original commits. The corrected implementation requires its own complete combined execution before qualification.

```sh
bun run test --workers=1 packages/board/src/model/tiny-zoom.test.ts packages/checks/src/server/board-access.test.ts
```
