# FN-SHEET · SHEET · Information

[Registered operation and WORK-F1](../../../coverage/specifications.json) · [N05](../../../capabilities.md) · [Sampling policy](../../../coverage/expanded-plan.md#L272)

## Calculation

Users choose `SHEET([value])` from formula suggestions. Agents discover the same arity via workbooks.formulas() or the formulas capabilities page and enter it through setCells. Return the one-based position of the current worksheet, a named worksheet or the worksheet containing a reference. Compare text names without regard to case. Recompute on workbook structure changes, including insertion, movement and renaming. Export using _xlfn.SHEET. See the [Excel reference](https://support.microsoft.com/en-us/excel/functions/sheet-function).

Accept at most one argument. Wrong arity returns #VALUE!. Use the reference location even when its target is an error cell. Propagate existing error literals. An unknown worksheet name gives #N/A and an invalid nontext scalar gives #VALUE!. Use the first sheet of a multi-sheet reference. Resolve the current workbook only. Unsupported external references and nonworksheet tabs remain subject to workbook import restrictions. Validate them separately.

## Acceptance and boundaries

- With Jan, Feb and Mar in that order, SHEET("Feb") returns 2 and SHEET(Mar!B1) returns 3. Test multiple tab arrangements and worksheet names with spaces. Check at least twelve independent samples, including invalid input, rounding and limits. Native comparisons stay separate.
- Preserve existing registrations. Show argument hints, track referenced cells, recalculate downstream values on edit and replay the original results on undo and redo.
- Export the expression using the existing Excel name mapping and store its calculated value. Reopen the XLSX in a fresh session and edit a precedent there without changing the source.
- Keep discovery read-only. Use the existing workbook permission, organization, revision, conflict and retry checks. Reject unauthorized edits and keep concurrent workbooks independent. A repeated change ID cannot apply twice.
- Use workbook-local tab positions and the current reference. Charge a name search per tab. No cell scan or host metadata access. Keep all state local to the calculation. Depend on the typed function registry, editor help, workbook references and tab order, setCells, XLSX and agent clients. Main owns integrated gates, native Excel fixtures and release decisions.
