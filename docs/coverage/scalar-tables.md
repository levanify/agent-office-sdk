# Extended flat tables

## RT-02, RT-03, RT-04 and CMD-RECORDS-RENAME-OPTION

An operator may explicitly enable scalarFields alongside contactTables. Neither flag is enabled by default. The existing contact provider continues to reject richer tables. The extended provider adds decimal, currency, date, choice, rating and flag fields without enabling file or person references, forms, relations, calculations, comments or row hierarchies. Preserve the same restrictions on request, recorded edits, imports, copy, reopen and isolated worker tasks. Announcements still govern which commands are available. Withdrawing an announcement removes the corresponding editor affordance. A viewer may inspect but cannot edit.

The existing createTable input lists field configurations. Object reads must return ordered field definitions, including decimal precision and unit, currency code, date kind, choice option IDs with labels and multiplicity, and maximum rating. Store a date as a calendar day without a time zone conversion. Keep exact decimal strings alongside their original display, including zeros and signs. Sort a table read with distinct field IDs and directions, applying later keys on ties and leaving nulls last. Sorting is a private projection. Preserve the original order, revision, undo and redo. Reject malformed, misplaced or unknown sorts.

Single and multiple selections use option IDs. Rename an option without rewriting stored row values. Show current labels, enforce the selection limit and preserve ID order. Ratings begin at one and are bounded by the configured maximum. The three toggle states are unset, false and true. Invalid field definitions or row values fail atomically. Persist these distinctions through export, import, undo, redo, repeated edits, another client and a worker restart.

Exercise these operations in the browser using a deployed server with synthetic announcements. Verify the same schemas, projections, changes and refusals through the installed client, HTTP and MCP. Keep production approvals, external Office evidence and performance budgets independent.
