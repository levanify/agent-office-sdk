# SL-26 · D04 and D08 · Editable presentation diagrams

Start from `8806663870c68267b0cd0c7c92834b2d9a3414a5`. Follow
[the hierarchy requirement](expanded-plan.md#L1630). Existing
Decks reads an imported diagram's stored drawing. It has no way
to create a hierarchy or change its nodes.

## Diagram contract

Register `setDiagram` for editors. Use `action` to distinguish
create, add, move, promote, demote, rename, remove and layout.
Create accepts a slide, optional name, position in points, layout
of `down` or `right`, and an ordered list of 1–128 nodes. A node
has a stable positive integer `id`, a `parent` ID or null for a
root, and nonblank `text`. A diagram change names a shape by its
address or stable ID. Move takes a destination parent and a
zero-based index in its child list after removing the moved node.
Promote inserts after the old parent. Demote adopts the preceding
sibling as parent. Removal takes the subtree with it. Refuse
unknown, duplicate, self, cyclic and disconnected links, invalid
sibling slots, an empty final tree, and editing an unsupported
imported diagram. Operations preserve untouched nodes and update
the drawing and ordering together.

Return the layout and ordered nodes through `diagram` on targeted
object and content replies. Preserve the presentation's historical
display, hidden-content rules and unrelated imported diagrams. The
editor uses the same operations for creation and tree editing.
A conflicting change to the same diagram must not apply silently.
History, snapshots and exported files keep the native graph and
drawing synchronized. Do not make a private text blob authoritative.

## Native shape and checks

Passive structural inspection of the approved Apache POI and Open
XML SDK samples identified separate diagram data, layout, quick
style and colour parts and, where present, a diagram drawing.
The model's drawing extension identifies a slide relationship.
Presentation points associate drawing nodes with semantic points.
Use original layout and paint definitions, standard relationship
types, native data points and typed connections, and a rendered
drawing. No reference content or layout files are copied.

Check the independent saved package and painted output. Promote
and reorder siblings, move and relabel a subtree, add and remove,
switch orientation, undo, redo, duplicate, reopen and check agent
real-time behavior and authorization. Native PowerPoint validation
and high-load performance are separate holds. Do not assume arbitrary
imported templates can be rewritten by a bounded layout engine.

## Focused results through 241fb5aa

The three independent SDK failures in `60f0b2f0` rejected creation.
`8056d014` binds the new command to SL-26. `acd77feb` supplies the
native graph, layout, rendering, slide copy and targeted replies.
The SDK reopened exported PowerPoint packages, checked package
relationships and presentation points separately from labels and
glyphs, and rejected stale conflicting edits. The deck edit matrix
also exercised exact undo, replay, snapshot and clean export.

The initial browser attempt at `1dab45fe` used an unannounced
server. The button was missing before the change and disabled after
it as required by the release boundary. For the accepted reproduction
`a62ff0da` enabled addSlide and setDiagram **only in the test
server**. It still found zero Insert hierarchy buttons before the
editor change. All 41 assertions passed after `241fb5aa` in a local
Chromium session against an isolated temporary database. This covers
the Format panel, agent access and discovery, invalid and denied edits,
cross-client idempotency, undo, redo and a downloaded PPTX reimport.
Cleanup passed. No production announcement was added.

The focused SDK run passed 81 cases, including the D10 regression
reported separately. Strict engine, server and browser types, targeted
lint and formatting passed. The coordinator checks the new command
pin and its first-failure history during integration. The local branch
predates the registry for new command files.

The two layouts are original, limited hierarchy definitions. Editing is
restricted to the supported native model. Other imported templates
remain display-only. Keep the release hold for a native PowerPoint
edit, layout regeneration, save and reopen, integrated checks,
performance and the existing release announcement process.

## Direct diagram copy · SL-26 D08

Copying one hierarchy through copyShapes must allocate a separate
native drawing and copy the model's drawing relationship along with
the ordinary slide references. Test two diagrams on one slide,
including an independent duplicate on the same slide, plus copying
to another slide with an existing diagram. Rename only the duplicate,
delete its source, export, reopen, and inspect both the node labels
and the part relationships. Check undo, redo and the persisted
native labels separately. Preserve all other shape-copy behavior.

In `ce76975e` both direct-copy cases exported only two drawings for
three diagrams. On the same slide renaming the copy also replaced
the original drawing. `537a4749` reserves drawing IDs across the copy,
carries the extra relationship target and updates the copied native
extension. Both cases passed together with 109 more across deck edits,
cross-deck copying, connectors, hidden content and the initial hierarchy
tests. Focused lint, formatting, engine and server types passed.
