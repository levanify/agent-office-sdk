# FN-DGET · DGET · Database functions

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `DGET(database, field, criteria)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the selected scalar from a single match, including text, logical values or the source error. Return #VALUE! for no matches and #NUM! for multiple matches. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/dget-function).

Read a rectangular table with a header row and at least one record. The field is a case-insensitive heading or a one-based column number. Require a criteria header and at least one condition row. Match rows once if any condition row succeeds. Within a condition row require every populated condition, including repeated column headings. Empty conditions impose no restriction. Plain text matches a prefix, explicit equality permits exact matches, and comparison operators and wildcard escapes use workbook rules. Use the workbook date system for date criteria. See [advanced criteria](https://support.microsoft.com/en-us/excel/filter-by-using-advanced-criteria).

Return #VALUE! on invalid arity, invalid fields, invalid header shape or unknown criteria headings. Do not run arbitrary formulas as row predicates. Relative formula criteria under unrelated headings remain unsupported. Propagate criteria errors. Ignore errors outside matched fields. Preserve the unprefixed name. Verify native conventions for mixed inputs, missing fields and blank rows separately.

## Acceptance and boundaries

- An exact unique label returns the corresponding amount. A prefix shared by two labels produces #NUM!. Test numeric and named fields, repeated headings, row alternatives and edited ranges. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Index headings, compile criteria once per call and charge row comparisons to the calculation budget. Storage is bounded by the headers, criteria and selected records. Keep all state local to the calculation. Depend on the typed function registry, editor help, workbook criteria matching, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
