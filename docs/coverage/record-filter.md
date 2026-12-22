# Typed record filtering

## RT-31

A records object read at a table may include a private recordFilter with mode all or any and a nonempty list of clauses. Each clause tests equality of a field's normalized value against a typed string, Boolean, number or null. Null means unset and is distinct from a false flag or empty string. A clause may group simple tests with the other mode. Refuse malformed clauses, unknown fields and incompatible types. The editor can build and clear conjunctions and alternatives without storing the user's comparison values in browser storage.

Apply a filter before sorting, paging or projecting columns. Bind continuations to the complete predicate and file revision. Do not write history, affect other users or grant access. A viewer can filter an accessible table. An unauthorized caller sees no data. A host without a records provider omits the field from discovery. Exercise a real browser, an installed SDK, HTTP and MCP, including invalid filters, a changed cursor and clearing the filter to restore all rows.
