# SL-31 · D09 · Native slide-table cell appearance

Baseline `ae5c5810552b5a05ada6e6a67e8843c1c8120114`.
[Cell formatting](expanded-plan.md#L1640) uses `setTableCells` and
`setTableLayout`. Keep the input and conflict contracts. Extend targeted
table-cell object and content reads with `tableCell.appearance`.

Resolve the owner's style name, fill kind and source, text runs with
font, size, colour, bold and italic, vertical anchor, four margins
in points and the visible border segments on each side. Resolve
styles with the slide theme, saved table style, header and band rules
and cell overrides from the renderer. Expose a segment per adjacent
row or column along a merged edge in reading order. Cell overrides
win over inherited styles. Include the colour and point width of
each visible line. Preserve the first cell's text style when editing
the shared border from the next cell. Reflect style changes after
undo, redo, snapshots and PPTX import.

Expose per-side margin and border controls in Format alongside the
existing colour, table style, text, anchor and dimension controls.
Use typed SDK and real HTTP, MCP, agent and browser flows. Verify
rendered segments and independently inspect native dimensions, text
and opposite edges. Reject out-of-range values without changing the
file. Keep native PowerPoint, performance and release checks separate.

## Focused results

At `c2242697` three SDK cases failed because cell reads lacked their
appearance. At `8208db11` all 11 cases passed across three files
with 135 assertions. The synthetic presentation retained two native
38,100-unit edges and the renderer drew one 3-point line between
the cells. An independently coloured two-segment merged edge,
heading inheritance, theme replacement, text and margins survived
the applicable edits. Direct package inspection, snapshots and PPTX
reopening agreed on the shared line.

The browser at `92d522de` found no Apply border control. At
`4ddcaf2e` the isolated PostgreSQL and Chromium case passed 25
assertions, including a margin, opposite-side inspection, removing
and reapplying the line, permission refusals, an agent's italic edit,
concurrent retry through MCP and HTTP, undo, redo and PPTX copy.
Strict engine, server and browser types, lint, formatting and 29
locally pinned proof histories passed. Other fill kinds report the
kind and source, with RGB and opacity for solid fills. Native Office
appearance, performance, combined checks and release remain open.
