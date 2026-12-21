# FN-DSTDEVP · DSTDEVP · Database functions

[Registered operation and WORK-F3](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `DSTDEVP(database, field, criteria)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the population standard deviation of numeric matches. Fewer than 1 numeric matches return #DIV/0!. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/dstdevp-function).

Read a rectangular table with a header row and at least one record. The field is a case-insensitive heading or a one-based column number. Require a criteria header and at least one condition row. Match rows once if any condition row succeeds. Within a condition row require every populated condition, including repeated column headings. Empty conditions impose no restriction. Plain text matches a prefix, explicit equality permits exact matches, and comparison operators and wildcard escapes use workbook rules. Use the workbook date system for date criteria. See [advanced criteria](https://support.microsoft.com/en-us/excel/filter-by-using-advanced-criteria).

Return #VALUE! on invalid arity, invalid fields, invalid header shape or unknown criteria headings. Do not run arbitrary formulas as row predicates. Relative formula criteria under unrelated headings remain unsupported. Propagate criteria errors. Ignore errors outside matched fields. Propagate matched errors and ignore blank, text and logical values. Preserve the unprefixed name. Verify native conventions for mixed inputs, missing fields and blank rows separately.

## Acceptance and boundaries

- 2 and 6 give the square root of 4. Test numeric and named fields, repeated headings, row alternatives and edited ranges. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Index headings, compile criteria once per call and charge row comparisons to the calculation budget. Storage is bounded by the headers, criteria and selected records. Keep all state local to the calculation. Depend on the typed function registry, editor help, workbook criteria matching, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
