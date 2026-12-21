# Optional Board frame provider

WORK-K2 serves BO-01 world geometry and BO-02 frame containment through the
same server actions as the Office providers. An embedding host explicitly
installs the Board frame provider in createServer. Its worker must use the
same registry. The default Office registry, import suffixes and editor choices
stay unchanged. Without that provider creation of a Board is invalid.
No host may claim a records or PDF editor from this work.

An agent discovers board and its frame operations on an installed host.
The shared create and search inputs accept board. A fetch of an object
returns its stable ID, label, parent or null, world x and y, positive width
and height, clipping and lock state. A page contains at most the requested
number of frames in paint order. World coordinates include ancestor motion.
Moving an ancestor must change the read mark of a child. Reject unknown
places, incompatible spreadsheet filters and unsupported formats.

Editors can create, rename, lock, move and reparent ordinary frames.
Keep the existing Board transaction checks, including atomic failure for
cycles and locked ancestors. Replaying a request has one effect. Undo and
reopen preserve hierarchy and world geometry. A viewer may inspect but
cannot edit. A different organisation cannot read the file. Verify discovery,
round trips and refusals across the typed engine, HTTP and MCP.

Only ordinary frame snapshots belong to this provider. Refuse richer
snapshots instead of leaking or silently discarding comments, bindings or
other objects. This subset does not claim the remaining Board commands,
camera session, browser editor, import, export, external Office validation
or performance budgets. Further providers and release evidence stay open.

## WORK-K2 and BO-02 stored changes

Apply the ordinary frame constraint to stored addFrame requests as well as
file open. A stored creation may carry the assigned ID, a null parent and an
unlocked frame. It must not introduce visibility, rich content or relations
that the public addFrame input cannot author. Refuse the whole batch and
keep the last valid snapshot usable.

Viewer and commenter snapshots describe the current frames. Live updates
for those roles must omit previous labels and undo data. Require a fresh
snapshot when a change contains history that cannot be shared.
Editors retain the complete change for replay and undo.

## WORK-K2 installed metadata

An embedded host must describe the kinds it can serve on both input and
output. A host without Boards omits Board frame geometry and the board
kind from the reply descriptions. An installed Board host includes them.
A host using the same Contract instance for different registries must not
share the previously selected kinds. A search scoped to an uninstalled
kind is invalid even when that kind exists on a different server.

## F05 and WORK-K2 Office fixtures

Every default Office file kind must still round trip its package through
the preservation checks. Bind their test tables to the Office reader type
returned by joinedTypes. Keep the cases for all three original formats
and every intentional loss of data. A separate Board host does not make
Boards an Office import format.

## BO-01 selected frame reads

When place is a frame ID, look up its ancestors and return the same
world geometry, label and mark as the outline and object pages. The
cost of this lookup should depend on ancestry depth, not unrelated
frames. Measure a last-frame object read at 50, 500 and 5,000 roots.
Use the same public operations and fixture for both runs. Record 100
samples per size after ten warm-up reads. Keep the result diagnostic.
No Board performance budget has been approved for release.

## F06 Office page comparisons

Page comparisons use the same Office provider type as the package
preservation checks. Retain both spreadsheet and deck fixtures and
every existing comparison against LibreOffice.

## Focused development evidence

The branch starts from `6fc28da9`. Six failing assertions at `25e483a6`,
`a99564c8` and `675db61d` cover missing Board support, stored rich objects,
exposure of earlier labels and uninstalled reply metadata. Their original
receipts remain linked in the [claims](claims.json).

The focused Bun 1.5.0 run at `f18e9cc4` checks these outcomes.

| Suite | Result |
| --- | --- |
| Board engine | 96 passed in 28 files |
| Served provider and discovery cases plus F05 Office package preservation | 33 passed in 6 files |
| Isolated PostgreSQL 16, local HTTP and MCP, including the existing installed-products and format-availability cases | 4 passed in 3 files |
| Changed sources, test and fixture digests, case bindings and receipts | 84 dependent claims checked |

The strict server type check, all 21 repository lint rules, Bun and Oxlint
passed for the checks run here. Formatting passed for all 24 changed
TypeScript files. The F06 page comparisons require the coordinated
LibreOffice run.

The transport run uses one temporary database and a loopback server.
An agent creates a board, retries an edit on the other transport, pages
objects, reparents a child and moves its ancestor. Both transports see the
same resulting world position. Undo restores the position. Both transports
deny viewer writes and refuse reads from another organisation. This
exercise does not establish production worker support or release parity.

For SH-65, the [retained Excel workbook replay](evidence/native/sh-65-replay-cb6a6a64.json)
at `cb6a6a64` reads the expected moved note at B3. This checks the SDK
against an existing saved fixture. No new native Office trial was run.

The diagnostic below uses the same local SDK frame read before and after
`fe080a6a`. Each sample reads the last root by ID and checks the returned
world coordinate. Values are p95 milliseconds across 100 samples after ten
warm-ups for each size. Database and network time are excluded.

| Root frames | Before | After |
| ---: | ---: | ---: |
| 50 | 0.020375 | 0.008791 |
| 500 | 0.134750 | 0.005250 |
| 5,000 | 1.170708 | 0.002708 |

WORK-K2, BO-01 and BO-02 stay partial. The next Board unit needs an
authorised editor with viewport controls, followed by richer frame
operations and validation on the production worker path. RT-01 and PD-01
still require separate providers. The seven action contracts require
the coordinator's reviewed addendum. Full combined checks, native holds
and release evidence remain separate.

## WORK-K2 production worker selection

An explicit `boardFrames: true` on `startServer` installs the frame provider
beside the three Office readers and selects it for production work. A host
that uses `createServer` with a separate `fileWorkers` workshop must pass the
same option to that workshop. The host selection stays outside action inputs.
A default worker refuses Board creation. A worker selected for Boards must
serve ordinary frames, return stable world bounds and preserve their bytes.
Verify both capped child processes and private socket workers. A missing
isolated service must keep refusing work. Never fall back to a local worker.

Preserve existing announcement filtering. Installing a provider does not
publish any of its edits. A host can supply its own announcement list.
Verify hidden Board edits before announcement, the exact five after host
announcement and the same frame position after a worker and server restart.
The shared published list and the three default Office readers stay intact.

A default worker also refuses a Board snapshot passed for a read, copy or
comparison. A provider choice inside a task payload must not grant access
to a provider. Only host configuration selects the registry.

### Host configuration

For `createServer`, include `boardFrames()` in `types`. If you supply
`fileWorkers`, pass `{ boardFrames: true }` in its third argument. Keep
the configured worker sockets and limits. For `startServer`, the single
`boardFrames: true` option configures the host and the worker pool.
The existing `announced` policy controls which installed edits appear.

The following host example assumes an approved set of host announcements.
It preserves the built-in promises. Listing a new promise persists it in
the host's record and database. Use the host's actual announcement date.

```ts
import { ownList, startServer, type StartOptions } from '@office/server'

async function hostBoards(options: StartOptions, on: string) {
  const prior = options.announced ?? await ownList()
  const names = ['addFrame', 'lockFrame', 'moveFrame', 'renameFrame', 'reparentFrame']
  const edits = Object.fromEntries(names.map(name => ['edit board ' + name, on]))
  return startServer({
    ...options,
    boardFrames: true,
    announced: { ...prior, announced: { ...edits, ...prior.announced } },
  })
}
```

On HTTP or MCP, fetch `{ id: "board", what: "capabilities" }` and check
the returned operation IDs. A host with only these five Board announcements
returns `board.addFrame`, `board.lockFrame`, `board.moveFrame`,
`board.renameFrame` and `board.reparentFrame`. An installed host without
Board announcements and with the built-in list returns no Board operations.
Fetch again with a file ID and the operation ID in `place` for the schema,
example and effective permission. Keep the file's request, seen and revision
values for an edit. The provider flag does not grant any user an editor role.

## BO-01 and BO-02 workspace camera

An announced Board can be opened from a file link, the workspace list or an
artifact card. Show Board in New only when the server advertises addFrame
for Board. Keep the existing Office import suffixes and editor paths. Do
not offer Office downloads or comments for a frame-only Board.

Use the existing live file connection for permissions, local changes,
undo, redo and reconnect. A viewer can navigate but cannot edit. A failed
discovery cannot enable editing. A user can add, select, label, lock, move
and reparent a frame. Preserve the world position on reparent. Moving a
parent moves its descendants. Locked frames and cycles preserve the last
saved state. A refused operation explains why.

Keep the camera in the user's editor session. A distant selection can be
brought into view by name. Support pan and zoom without changing the
shared revision. Use the spatial index to cull offscreen geometry and
honour ancestor clipping. A selected frame exposes its world coordinates.
Check that a distant child, a parent move and undo agree with an agent's
fresh read, and that a viewer can navigate the same saved Board.

### WORK-K3 mounting and WORK-K2 frame controls

Two token-authenticated Office workspaces mounted beside chat on one page
can open the same Board. Register each camera and selection per editor.
Zooming or selecting in one editor leaves the other editor's camera and
selection unchanged. Both still receive shared frame changes. If a host
announces addFrame alone, it can create frames but the editor does not
offer movement, renaming, parenting or locking. Keep the other workspace
and file types usable. This covers mounting only. Plugin registration,
disposal, dependency checks and the sample formula remain separate.

### WORK-K2 default React registration

Keep the public Office.join connection restricted to the three Office
formats. Opening the default workspace cannot register an editor for a
Board. A host opts in with the boardFrames prop on OfficeWorkspace.
The example app and example chat opt in. Their servers still decide
whether to install Board support and announce any of its operations.
Never infer server support from the browser's editor registration.
The same OfficeProvider cannot switch between registration modes with
open files. Keep the original public consumer comparison intact.

## Focused worker and editor verification

On `f1b24490`, 14 tests across nine files exercised server startup,
provider discovery, HTTP and MCP reads and edits, denied worker tasks,
capped processes, sockets, retries and isolation. The server type check
and the worker lint checks passed. Startup and browser runs used private
local PostgreSQL databases that were removed after each trial.

On `432e2b4e`, selecting a Board found no editor and the announced host
had no Board creation item. On `f1b24490`, the [embedded workspace case](evidence/work-k3-f1b24490-board-editor-red.json)
also failed to find the saved Board. The initial editor passed the
workspace checks but failed the public React consumer comparison and
the [default registration case](evidence/work-k2-cf23d786-board-editor-red.json).
The new workspace prop separates the registered editors and keeps the
Office-only public connection intact. With Board support enabled, use
`<OfficeWorkspace boardFrames />` inside an OfficeProvider. Use a separate
provider for each editor configuration. The public description is read
without cookies, bearer tokens or connection headers.

On `bcadcc48`, all 95 cases across 22 files passed. The 11 browser and
build cases covered the new workflows, the Bun chat build and the
existing embedded workspace suite. They included a viewer opening at
a frame, live MCP changes, parent motion, reparenting, locking, undo,
redo, a distant selection, save and reload, two independent cameras
and a host announcing addFrame alone. The other 84 cases covered
workspace registration, live connections and the unchanged published
React consumer comparison. Browser and server type checks, focused
lint, formatting and declaration emission passed.

WORK-K2, WORK-K3, BO-01 and BO-02 remain partial. Only the five listed
frame operations are available on an opted-in server. Camera state
belongs to the current editor instance. Browser tests use local chat
embedding and real artifact operations without calling a hosted model.
They do not verify model-mediated editing, installed SDK archives or
a release performance budget. Other Board operations, broader plugin
registration, RT-01 and PD-01 need separate work. The coordinator owns
combined checks and contract review. All existing Office, native and
owner holds still apply.
