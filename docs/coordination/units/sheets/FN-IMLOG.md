# FN-IMLOG · IMLOG · Engineering

[Registered operation and SH-43](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `IMLOG(value, base)` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the principal complex logarithm divided by the natural logarithm of the specified positive real base. Zero input and nonpositive bases yield #NUM!. A base of one yields #DIV/0! under workbook LOG rules. See the [Google Sheets engineering functions](https://support.google.com/docs/table/25273/) and [IMLOG rules](https://support.google.com/docs/answer/9366486?hl=en). Preserve extension spelling through XLSX. Identify the need for a compatible export engine in the editor.

Use existing complex text conversion, retain i or j, and write a compact text result. Reject malformed complex syntax with #NUM!, logical complex arguments or invalid arity with #VALUE!, and pass through cell errors. Broadcast scalar calls over arrays. Preserve the existing large angle calculation limit for complex trigonometry and existing numeric base coercion. Confirm error conventions and nonstandard text separately.

## Acceptance and boundaries

- IMLOG(100,10) returns the numeric text 2. IMLOG("i",2) has imaginary component π/(2 ln 2). Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use bounded scalar operations with standard charged broadcast work. Keep all state local to the calculation. Depend on the typed function registry, editor help, complex parsing and formatting, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
