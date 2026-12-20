# OFFICE-1 · Native source cache restoration on chart undo

[Registered OFFICE-1](../../../coverage/specifications.json) · [native editable data](../../../coverage/expanded-plan.md#L1145) · SH-55 · H11

## Purpose and behavior

When a person or agent changes a native worksheet chart and undoes that change, the downloaded XLSX must recover the original editable chart part, including the exact spelling of imported cached numbers. A genuine change to the cells supplying the plot must still update the chart on export and reopen. This is the workbook portion of OFFICE-1. Native PowerPoint Edit Data remains a separate integration check.

## Contract

- Open an authorized workbook, resolve a chart by permanent ID, check and apply an existing chart edit with its existing touches and inverse. Output is the saved native chart part, including formula references, points and formats. No new edit surface, access grant or file read is introduced.
- Restore the whole original chart XML after undo with unchanged data, even for calculated sources whose original Office results have different precision or notation. Do not suppress genuine value changes by comparing within a tolerance. Saving twice must agree. Replay on a separate copy cannot mutate the first workbook.
- Preserve valid edited source cells and dependent formula results across chart undo. Real data changes take precedence over previous chart caches. Missing targets, incompatible edits and malformed input keep their existing refusals. Do not revive deleted sources or resolve external references.
- Use the existing workbook and chart representations, with per-file state only. Keep existing range and edit limits. Avoid extra full-workbook passes on every plotted point. Keep untouched XML and unsupported content intact.

## Acceptance and dependencies

Use the real Apache POI 47813.xlsx fixture with chart g_2a0 and Numbers!B3 supplied by SIN of the angle in A3. Compare before and after chart undo byte for byte, including 1.7452406437283512E-2. Exercise a changed input, save, reopen and check the plotted result. Confirm an independent copy and undo of the data edit. Run the unchanged H11 Office chain suite including chain 35. Dependencies are the public artifact protocol, chart edits, Sheets formula and export engines and the read-only Office corpus. No changes to workbook math, protected answers or central registries. Main coordinates integrated checks, benchmarks and native Office.

## Native source worksheet fidelity

After restoring the chart part, H11 also detected that the writer expanded a shared COS formula in C92 and removed the original row spans. For a restored native chart, the unchanged plotted cells must use the same saved results in the worksheet and in the chart. Check the whole Numbers worksheet after undo and after snapshot reopen. Confirm that editing the angle at A92 updates both the chart and the worksheet result. Do not replace a changed formula, an unrelated cell, a changed style or an export refusal with old content. Keep the source selection local to one export.
