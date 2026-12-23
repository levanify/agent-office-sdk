# Extended flat tables

## RT-02, RT-03, RT-04 and CMD-RECORDS-RENAME-OPTION

An operator may explicitly enable scalarFields alongside contactTables. Neither flag is enabled by default. The existing contact provider continues to reject richer tables. The extended provider adds decimal, currency, date, choice, rating and flag fields without enabling file or person references, forms, relations, calculations, comments or row hierarchies. Preserve the same restrictions on request, recorded edits, imports, copy, reopen and isolated worker tasks. Announcements still govern which commands are available. Withdrawing an announcement removes the corresponding editor affordance. A viewer may inspect but cannot edit.

The existing createTable input lists field configurations. Object reads must return ordered field definitions, including decimal precision and unit, currency code, date kind, choice option IDs with labels and multiplicity, and maximum rating. Store a date as a calendar day without a time zone conversion. Keep exact decimal strings alongside their original display, including zeros and signs. Sort a table read with distinct field IDs and directions, applying later keys on ties and leaving nulls last. Sorting is a private projection. Preserve the original order, revision, undo and redo. Reject malformed, misplaced or unknown sorts.

Single and multiple selections use option IDs. Rename an option without rewriting stored row values. Show current labels, enforce the selection limit and preserve ID order. Ratings begin at one and are bounded by the configured maximum. The three toggle states are unset, false and true. Invalid field definitions or row values fail atomically. Persist these distinctions through export, import, undo, redo, repeated edits, another client and a worker restart.

Exercise these operations in the browser using a deployed server with synthetic announcements. Verify the same schemas, projections, changes and refusals through the installed client, HTTP and MCP. Keep production approvals, external Office evidence and performance budgets independent.

## Focused verification

The isolated f115fa57 case required the opt-in provider to accept a scalar table and add its first row. It returned a refusal. The contact-only provider and worker knew only four contact field kinds. Product revision 7f8bf549 adds a distinct flat scalar profile. The default provider still refuses richer snapshots and stored edits. Set both contactTables and scalarFields to true when starting the server or use contactTables({ scalarFields: true }) when explicitly assembling a registry.

For sorted reads, fetch the object at the table ID with recordOrder set to a list of field and direction pairs. Fetch the next page with the same table, revision and order. A changed order invalidates the cursor. In the editor, select column headings in priority order. Successive clicks choose ascending, descending and unsorted. A choice column's Labels button updates labels without rewriting selections.

Four browser tests passed together with 38 assertions. An early version gave a column header and an input the same accessible label. The final version keeps headers distinct and identifies sort controls by their column and title. Client comparisons now select records by stable identity after matching the synthetic business values, since the default order is by generated record ID. The clean product revision passed 62 additional cases in 11 files, including contact ownership, worker isolation, SDK export, role checks, concurrency and projection across 26 checks per client. All three strict type projects and changed-file rules passed. These claims retain prior failures and share the same 78 transport measurements. They do not represent 312 independent measurements.

The coordinator must bind the combined fetch schema revision and shared source evidence after integration. Existing native Office, performance, announcement and release approval requirements remain open.
