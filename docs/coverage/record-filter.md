# Typed record filtering

## RT-31

A records object read at a table may include a private recordFilter with mode all or any and a nonempty list of clauses. Each clause tests equality of a field's normalized value against a typed string, Boolean, number or null. Null means unset and is distinct from a false flag or empty string. A clause may group simple tests with the other mode. Refuse malformed clauses, unknown fields and incompatible types. The editor can build and clear conjunctions and alternatives without storing the user's comparison values in browser storage.

Apply a filter before sorting, paging or projecting columns. Bind continuations to the complete predicate and file revision. Do not write history, affect other users or grant access. A viewer can filter an accessible table. An unauthorized caller sees no data. A host without a records provider omits the field from discovery. Exercise a real browser, an installed SDK, HTTP and MCP, including invalid filters, a changed cursor and clearing the filter to restore all rows.

## Focused verification

Case b8d80448 returned all four rows instead of the two matching a false flag. The private sort and projection path did not accept a predicate. Revision bda38266 applies the same typed predicate in the editor and over the server. A group may contain up to 64 conditions. The request accepts up to 64 conditions or groups at the top level. An editor or viewer chooses from normalized values in the current table. Keep filter values in memory only. Saving the tab layout stores only identifiers, ordering and frozen counts.

The clean product passed 12 cases in six files with 156 assertions. The installed SDK, HTTP and MCP agreed on all 14 observations per client. Browser checks confirmed clearing conditions restored all rows, a second caller's view stayed unchanged, and the revision did not advance. Changed-file rules, formatting and the three strict type projects passed. Integrated schema and release evidence remain separate.
