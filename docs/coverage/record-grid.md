# Private record grid

## RT-19 and RT-32

For an object read at a records table, a caller may send recordGrid with an ordered nonempty list of unique column IDs and a frozen count between zero and the column count. Return those columns in exactly that order and include the frozen count on projected records. Keep unselected values out of both the cell list and the text summary. This is a private presentation choice. It does not grant access, hide data from other authorized reads, mutate a file or enter history.

Apply the existing recordOrder first, including sorts on unselected columns. Respect subsequent sort keys and break exact ties by stable record ID. Bind a page continuation to the complete projection and sort, the caller, file and revision. Reject a changed projection or stale cursor. Refuse invalid settings, wrong file types and missing columns. A host without records does not advertise these inputs.

The browser must edit a real table of at least 2,000 rows with a bounded number of rendered rows. Preserve scroll position on an in-place record update. Allow users to select visible columns, adjust their order, freeze leading columns and maintain multiple private views. Retain only identifiers and layout settings for the current tab, scoped to user, file and table. Restore the active view after reload. A second user starts with the default layout. The installed SDK, HTTP and MCP must agree on projected values, ordering, cursor and permission checks.

## Focused verification

Case 8b3caf6f showed a sorted table still emitted all fields, including the omitted note in its text. Product 3fec424f projects cells and summaries together. Private reads use recordGrid with columns and frozen. The installed SDK, HTTP and MCP agreed on 17 observations each, including ID ties, changed projections, stale and cross-session cursors, access refusals, and reads after another writer changed the file. The 51 observations support both claims. On the same clean revision, grid, scalar and contact suites passed 17 tests and 336 assertions.

A browser imported a 2,000-row file, edited row 1,204 without losing the vertical offset, reordered and hid columns, froze a column during horizontal scrolling, sorted on two keys and restored its view after reload. Earlier attempts exposed the missing width of the sticky action column and a record address left active after closing the editor. Include that width when placing frozen columns and return to the table address on closing a row. The six browser regressions passed 55 assertions together. The browser mounts only rows around the viewport. The entire file is still held in memory.

Settings are private to this tab and scoped by the current person, file and table. The fetch contract revision and shared evidence still need integration. These focused checks do not measure the release performance budgets or replace native Office evidence.
