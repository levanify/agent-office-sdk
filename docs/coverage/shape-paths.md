# SL-27 and SL-27-EXT · D04 D08 · Polygon operations and editable vertices

Start at `ededd9192fda05556b19afde6eed95c8c5591af5`.
[The shape-path requirement](expanded-plan.md#L1631) calls for all
five Boolean operations and subsequent vertex edits. Existing
rendering accepts a DrawingML path but has no editing contract for it.

## Contract

Use `setShapePath` with an operation. Create takes a slide, optional
name and a list of three to 256 vertices in slide points. Close the
polygon implicitly. For a Boolean operation, give two to eight
distinct top-level straight-edged filled shapes on the same slide
in operand order. Preserve the first identity, paint and layer.
Consume the other operands together only after validation.

- Union includes points in at least one operand.
- Intersect requires all operands.
- Subtract removes every later operand from the first.
- Combine fills points covered an odd number of times.
- Fragment separates connected regions by which operands cover them.
  Additional pieces are real shapes that can be edited independently.

Report ordered contours with `hole` and slide-space `vertices` through
`shapePath` for supported targeted object and content reads. On one
shape use zero-based contour and vertex indices. Move changes the
given point, insert adds a point just after it, and remove closes
the gap. Keep opposite winding around holes, nonzero area and simple
contours. Preserve identity, paint and placement in native custom
geometry. PowerPoint storage uses integer EMUs. Use the same 0.001
point resolution as the path renderer. Refuse malformed, ambiguous,
degenerate, oversized or empty results before any mutation.

Do not silently flatten curves or alter grouped shapes, placeholders,
locked objects, attached connectors or text-bearing operands.
Bound total input and per-shape output to 256 vertices. Keep unsupported
cases visible. The Format panel uses the same operations and respects
edit permissions. Agent discovery and edits require a server that
announces the new command. Preserve production announcements.

## Checks

Use independent point-in-region and area assertions for overlap,
partial collinearity, disjoint islands and cutouts. Check XML winding
in an exported PPTX, transformed coordinates, undo and redo, reopening,
direct vertex moves, insertions, deletions, and atomic invalid/stale
requests. Check the editor, authorized and denied HTTP and MCP calls,
idempotent retry and export/reimport. Keep PowerPoint, performance
and release verification distinct.
