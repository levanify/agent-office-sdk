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

## Focused validation

The isolated revision `c16da618f9115469b763fffd7181b2bad6b11bba` failed all five new assertions. The child stayed at its old position during a parent drag, object replies lacked local and painted bounds, two requested world coordinates lost precision and reassigning the same parent changed saved bytes. Fix `38f475a49a0ff16f72b9d46b6f72eb2d42f10762` uses one clipping calculation for point reads, scenes and in-progress edits. A drag captures the pointer on the canvas, retains its original offset and checks the current revision on release. Position resolution keeps unchanged offsets and rejects an origin it cannot reproduce.

At `b4f6db4b87aff6d9cf01f72199c96045373e5da2` the Board package, worker, client, authorized host, editor and file cases passed all 182 tests across 48 files. Engine, browser and server types, repository lint on changed paths and formatting passed. The [150 client observations](evidence/bo-02-b4f6db4b-integration.json) compare the installed SDK, HTTP and MCP after each of add, rename, move, attach and detach. The served file check parses independently specified local JSON and exported SVG clips and labels. Native and timed checks are still due for BO-02 and each child command.

BO-01 retained all 24 cases and six first failures. [Its 60 client observations](evidence/bo-01-b4f6db4b-integration.json) matched the previous run. Its [prior SVG](evidence/bo-01-56cf5ef4-native.json) and [prior timing](evidence/bo-01-56cf5ef4-performance.json) records remain historical. Recheck both on the integrated revision after the changes to the frame model, position resolution, public Board API, editor, frame provider and response schema. The prior native and timing records cannot certify this revision.

The coordinator must reconcile the optional `frame.local` and nullable optional `frame.paint` fields in ACTION-FETCH with other additive schema changes. On this branch the output digest changes from `00150d68c972f9a6cbc4b7e148b5adfa28c8d76cddcff3676360dd5ee8ebaa1b` to `732a0af46944d62daa7249b36053c2b1c6ae05f77c89b4c64ec4bdef79684f4a`. Original schemas, prior measurements, rollout settings and approval records are unchanged. This focused run supplies no combined release verdict.
