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

## Focused results

The four SDK cases in `7251c0f4` failed at the missing command.
`a6094c54` implements closed polygon creation, splitting and tracing
boundaries, winding, native coordinate transforms and direct edits.
The generated command matched the committed specification byte for
byte. The independent measurements for two overlapping rectangles
gave 13,000 square points in the union, 3,000 in the intersection,
5,000 after subtraction, 10,000 under odd coverage and three separate
fragments of 3,000, 5,000 and 5,000. A contained cutout retained
opposite signed areas of 8,000 and −2,000. The suite also covered
shared edges, oblique intersections, disjoint shapes, three inputs,
round trips, invalid edits and conflicts against moving either shape.
An initial whole-shape write failed the move conflict check on the
first shape. Reporting position and appearance separately fixed it.
All 83 focused cases passed with 719 assertions.

The first browser setup predated the command and correctly failed
at the announcement gate. After SDK registration, `a2af06c9`
reproduced the missing Subtract button on an isolated announced
server. A first UI trial selected the first point when the numeral
matched both its visible label and the next point's index. The
result would cross the cutout, so the edit was refused. With distinct
labels including the coordinates, `1a23af30` passed all 41 Chromium
assertions on the same fixture, including API permission checks,
replay, undo, redo and reimport. Database cleanup passed. Strict
engine, server and browser types, targeted lint and formatting passed.

Keep the claims partial. Curves, grouped shapes and text-bearing
polygons remain outside this contract. No native application was run.
Combined checks, the command pin, native and performance evidence
and the existing production release gate remain open.
