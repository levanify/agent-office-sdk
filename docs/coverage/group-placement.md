# SL-23 and SL-24 · D08 · Slide geometry and stacking

Start from `7d99be36bcb9a0bdf06a9b91d2579ebec9d9d6ef`.
The [group and arrange requirements](expanded-plan.md#L1627) call
for fixed visual coordinates when nested groups dissolve, and even
spacing and stable order among unequal objects. Keep the existing
`groupShapes` and `arrangeShapes` edits and their native transforms.
Check them before changing any movement calculations. The existing
outline rounds positions, does not name parent groups and cannot
give sibling depth or the ordered members of a group.

## Inspection contract

Targeted object and content reads of a positioned slide shape return
`shapePlacement`. Its `frame` contains slide-space x, y, width and
height in points before its net rotation and flips. Its `groups`
lists stable containing group addresses from outermost to innermost.
`depth` is the zero-based back-to-front position among siblings.
Only groups include `members`, an array of direct child addresses
in that same order. Use the visible deck. Preserve ordinary text,
picture, table and connector details. Validate fields in SDK replies.

## Cases

Use rectangles of widths 30, 50 and 80 at x 10, 70 and 170. Their
20-point heights start at y 30. Group the first two and nest that
group with the third. Flip the outer group horizontally and rotate
90 degrees, then dissolve each group. Screen coordinates and visible
orientation stay fixed through these edits, undo, redo and reopening.
Verify physical group membership and layer order in PPTX. With
horizontal distribution across the three original objects, the two
gaps must each be 40 points. Check depth, stable order, movement
constraints and independent agents. Include the editor, typed SDK,
HTTP and MCP where exercised. Native Office and large-scale checks
remain separate.

## Focused evidence

`1dc79468` found two missing placement records and a client reply
that accepted invalid geometry. The fourth test already passed for
mixed-parent refusal, insufficient spacing inputs and concurrent
deletion. Native PPTX ordering already matched the expected names.
`500f8111` exposes the frame, depth, containing groups and ordered
children through both targeted read modes. No change to movement,
stacking or grouping algorithms was necessary.

All 39 focused SDK, client and adjacent movement checks passed. The
first group member occupied (115, 135) in the transformed slide and
kept that location after both levels were removed. Horizontal gaps
were 40 points within the set and 200 points across the whole slide.
The PPTX check independently traversed native group and child order.
`39bceb10` passed a separate 24-assertion Chromium and PostgreSQL
case through editor controls, HTTP and MCP. Both transports discovered
the operations and replayed one joint ungroup and ordering edit.
Viewer and tenant restrictions, undo, redo, reimport and database
cleanup passed. Engine and server types, targeted lint and formatting
and 13 claim histories with 71 linked files passed.

PowerPoint trials, broad performance measures, release qualification
and combined validation remain separate. The coordinator owns the
historical display guard and shared schema hashes on integration.
