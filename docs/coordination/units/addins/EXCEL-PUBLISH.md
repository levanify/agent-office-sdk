# EXCEL-PUBLISH · excel.publish

[Registered operation](../../../coverage/specifications.json#L673) under XL05. See [Appendix G](../../../coverage/expanded-plan.md#L2245).

A user reviews the exact outbound group and explicitly grants excel.publish for that one immutable payload. The agent sees only the grant and a validated receipt.

## Observable result

Use an authenticated provider scoped to a single tenant, principal, instance and binding. Check source approval, target authority and current revisions before and after the local preview. Require an unexpired editor grant. Refuse duplicate destinations, mixed decks, unapproved roles, pending or manual calculation, permission changes, malformed receipts and conflicting revisions. Concurrent invocations share one transaction. Retry after an uncertain result using the same request ID and identical payload.

## Boundaries

An isolated provider must stage all linked slide and table changes or none, deduplicate by tenant and request, verify live authority at commit and return the matching receipt. Retain the last successful revision for guarded revert. Revert carries IDs and revisions only. Bound work by the XL01 selection and 100 unique destinations. No network, tenant writes, background refresh or external identity inference in the add-in. Use XL02 bindings and the XL05 review policy. Main and platform verify persistent receipts, authenticated SDK, HTTP and MCP, Decks changes and native files separately.

## Authority changes during review

A visible local preview does not guarantee continued write access. If access to one destination is removed between preview and approval, refuse to issue the grant. Recheck after each host read and immediately before any provider call. A revoked or disconnected session cannot become actionable by reconnecting under a previously reviewed request. The agent sees only a bounded refusal. A provider failure never returns private diagnostics or prior worksheet values.

## Confirm the mapping alongside settled cells

Apply the [bound calculation review](EXCEL-RECONCILE.md) on preview and before commit. A changed chart definition invalidates the reviewed source even when all values remain identical. Return a refusal without cells and make no destination call. Retrying the same approval must preserve this result.
