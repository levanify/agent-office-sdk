# SH-51 · Filtered running totals, parent shares and rank

Apply the measure after filtering and grouping. Use the grouped row as the parent for share of row, the column subtotal for share of column, and the filtered grand total for share of total. For competition rank, order each column separately and leave the bottom totals row unranked. Running totals use the sorted visible columns, carry amounts through empty groups and retain the independent subtotal.

Use a filtered cancellation case. A has sales of 10,000,000,000,000,000, 1 and −10,000,000,000,000,000 across Q1 to Q3. Exclude an unrelated Q2 row. The third cumulative result and its subtotal must both be 1. Keep the running total linear in the number of displayed cells and retain existing error, missing group and overflow handling.

Use a second fixture with A at 4 plus 6, B at 4 plus 6 and C at 2 plus 3. Filter out a large B sale. The first row has shares 0.4 and 0.6 of its parent, and running values 4 and 10. Each ranked column has ranks 1, 1 and 3. Check source rows, invalid operations, repeating the same change, persistence and authorization. Verify editor controls and compare the installed client, HTTP and MCP. Keep editable native export, performance and release checks distinct.
