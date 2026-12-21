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
