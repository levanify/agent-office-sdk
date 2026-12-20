# EXCEL-REFRESH · excel.refresh

[Registered operation](../../../coverage/specifications.json#L675) under XL05. See [Appendix G](../../../coverage/expanded-plan.md#L2245).

For excel.refresh require a prior group revision, reread the same approved live source before sending and submit all dependent targets in one conditional operation. A different source, stale calculation or changed permission prevents the send.

## Observable result

Use an authenticated provider scoped to a single tenant, principal, instance and binding. Check source approval, target authority and current revisions before and after the local preview. Require an unexpired editor grant. Refuse duplicate destinations, mixed decks, unapproved roles, pending or manual calculation, permission changes, malformed receipts and conflicting revisions. Concurrent invocations share one transaction. Retry after an uncertain result using the same request ID and identical payload.

## Boundaries

An isolated provider must stage all linked slide and table changes or none, deduplicate by tenant and request, verify live authority at commit and return the matching receipt. Retain the last successful revision for guarded revert. Revert carries IDs and revisions only. Bound work by the XL01 selection and 100 unique destinations. No network, tenant writes, background refresh or external identity inference in the add-in. Use XL02 bindings and the XL05 review policy. Main and platform verify persistent receipts, authenticated SDK, HTTP and MCP, Decks changes and native files separately.

## Confirm the mapping alongside settled cells

Apply the [bound calculation review](EXCEL-RECONCILE.md) on preview and before commit. A changed chart definition invalidates the reviewed source even when all values remain identical. Return a refusal without cells and make no destination call. Retrying the same approval must preserve this result.
