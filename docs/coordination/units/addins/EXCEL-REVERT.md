# EXCEL-REVERT · excel.revert

[Registered operation](../../../coverage/specifications.json#L676) under XL05. See [Appendix G](../../../coverage/expanded-plan.md#L2245).

A user or approved agent reverts the last refresh by its exact receipt and group version. The destination provider restores only its owned projections, preserves unrelated edits and pauses automatic updates. No Excel write-back or fresh row transfer.

## Observable result

Use an authenticated provider scoped to a single tenant, principal, instance and binding. Check source approval, target authority and current revisions before and after the local preview. Require an unexpired editor grant. Refuse duplicate destinations, mixed decks, unapproved roles, pending or manual calculation, permission changes, malformed receipts and conflicting revisions. Concurrent invocations share one transaction. Retry after an uncertain result using the same request ID and identical payload.

## Boundaries

An isolated provider must stage all linked slide and table changes or none, deduplicate by tenant and request, verify live authority at commit and return the matching receipt. Retain the last successful revision for guarded revert. Revert carries IDs and revisions only. Bound work by the XL01 selection and 100 unique destinations. No network, tenant writes, background refresh or external identity inference in the add-in. Use XL02 bindings and the XL05 review policy. Main and platform verify persistent receipts, authenticated SDK, HTTP and MCP, Decks changes and native files separately.

## Limit the outbound revert

Compare the complete outbound preview and command with a fixture containing distinctive role headings. The user may supply a locally saved source definition for authorization. A revert transmits the approved binding, workbook, worksheet and chart IDs and the mapping revision. It must omit the saved key heading and measure headings along with all cell data. Do not reopen or recalculate the sheet just to request a revert. Include the prior request ID and the exact destination group version. Keep the affected slide and object IDs visible to the person approving the request. Revoke on loss of destination permission and require a paused receipt from the destination.
