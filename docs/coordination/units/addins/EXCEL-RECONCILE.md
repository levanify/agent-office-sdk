# EXCEL-RECONCILE · excel.reconcile

[Registered operation](../../../coverage/specifications.json#L674) under XL05. See [Appendix G](../../../coverage/expanded-plan.md#L2245).

A person grants excel.reconcile for one saved mapping. The agent can ask for a manual comparison report scoped to the chart ID and last observed change sequence. No values, addresses or row keys leave the host.

## Observable result

Read by binding after launch, even without a change event. Start with an explicit initial review, then compare the last successful role snapshot. Return the affected chart or an empty list on an identical repeat. For an unsettled calculation return stale and retain the previous sequence. Refuse missing or ambiguous mappings. Never write a file, acknowledge a publication, or mark a rendering as refreshed.

## Boundaries

Require ExcelApi 1.9, automatic calculation, a current approved instance, strict XL02 definition and an unexpired scoped provider before and after reading. Use host calculation state around the range read. Bound work by the XL01 cell limit and one pending read per grant. Store only a session-local comparison, clear authority on disconnect or revocation. Reopen conservatively flags first review. Native subscriptions, persistent external revisions and unattended cloud reads require separate integrated evidence through main and platform.

## A binding change during automatic calculation checks

Use the [XL02 source identity check](XL02.md) on each geometry and content batch. Calculation can be automatic and done while a competing editor replaces the saved mapping. In that case reject the read, even when the new source has the same rows, key and role names. A comparison must not report changes against the old chart. An approved publish or refresh must not submit data after losing the original mapping. Repeat the same check during preview and immediately before dispatch. Preserve stale-calculation refusals and the exact existing permissions and workspace scope.

Use a shared synthetic workbook with approved versioned commands. Verify a refusal without source data, lease retirement on a failed comparison, no destination call, idempotent retry and successful reads of the replacement by an independent pane. Batch identity loads with existing calculation and cell reads. Do not alter the workbook or publish remotely. Leave native timing and cross-service transaction proof to Main and Platform.
