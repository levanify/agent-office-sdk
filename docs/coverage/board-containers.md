# BO-02 · Containers in a shared Board

The [container contract](../coordination/units/boards/BO-02.md) applies to both the editor and installed clients. This unit covers CMD-BOARD-ADD-FRAME, CMD-BOARD-MOVE-FRAME, CMD-BOARD-RENAME-FRAME and CMD-BOARD-REPARENT-FRAME.

## Pointer and containment

The canvas must keep a primary pointer from press through release even if the pointer leaves the canvas or its frame is culled. Dragging a container previews the entire subtree at its new location. The clipped portion of each descendant is recalculated under all its ancestors, including when a nested child is dragged into or out of a clip. A preview changes neither the properties panel nor a second caller's read. Cancellation, loss of capture and a stationary release leave revision and history alone. On release, use the original pointer offset and zoom for a single world move at the captured revision. One undo restores the subtree. A concurrent edit must survive a stale release.

## Shared clients and files

Discover the four commands through the authorized artifact. Add, label, attach and translate a synthetic parent and child, detach without displacement, reopen after each command, repeat the same request without duplication and undo to the exact prior state. Prove refusals leave that state intact, including a cycle, a missing target and unauthorized writes. Check the typed installed client separately from HTTP and MCP. Use independent source geometry to compare parent identity, local coordinates on disk, world bounds and clipped SVG export after reloading. A browser rendering comparison concerns SVG only. Board JSON does not imply Office interchange.

Measure the cost of actual container edits and clipped reads against declared fixture sizes and budgets. Keep compatibility, functional checks and measured results separate. Preserve BO-01's camera, view permissions and historical evidence.

## Frame reads

ACTION-FETCH returns each frame's parent-relative origin in `frame.local`, its world origin and size in `frame.x`, `frame.y`, `frame.width` and `frame.height`, and its clipped world rectangle in `frame.paint`. A fully clipped frame retains its identity and local geometry and has null paint. Use the same shape for object lists, individual addresses and visible camera results. Older payloads without these additive fields remain readable. A single address walks its ancestor chain. A whole scene visits each frame in hierarchy order. The frame edit response and stale-read checks use the same geometry as the authorized read.

## Representable origins

When moving or attaching an object, converting the requested world origin to a parent-relative offset and back must reproduce both world coordinates. If the parent is so far away that the nearest local offset erases a coordinate, refuse the edit as invalid. Preserve all prior identities, coordinates, revision and undo history. A nearby exactly representable offset must still succeed. Retaining the same parent and world position must preserve the original local coordinates.
