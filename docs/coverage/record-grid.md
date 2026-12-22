# Private record grid

## RT-19 and RT-32

For an object read at a records table, a caller may send recordGrid with an ordered nonempty list of unique column IDs and a frozen count between zero and the column count. Return those columns in exactly that order and include the frozen count on projected records. Keep unselected values out of both the cell list and the text summary. This is a private presentation choice. It does not grant access, hide data from other authorized reads, mutate a file or enter history.

Apply the existing recordOrder first, including sorts on unselected columns. Respect subsequent sort keys and break exact ties by stable record ID. Bind a page continuation to the complete projection and sort, the caller, file and revision. Reject a changed projection or stale cursor. Refuse invalid settings, wrong file types and missing columns. A host without records does not advertise these inputs.

The browser must edit a real table of at least 2,000 rows with a bounded number of rendered rows. Preserve scroll position on an in-place record update. Allow users to select visible columns, adjust their order, freeze leading columns and maintain multiple private views. Retain only identifiers and layout settings for the current tab, scoped to user, file and table. Restore the active view after reload. A second user starts with the default layout. The installed SDK, HTTP and MCP must agree on projected values, ordering, cursor and permission checks.
