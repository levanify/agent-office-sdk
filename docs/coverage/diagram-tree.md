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
