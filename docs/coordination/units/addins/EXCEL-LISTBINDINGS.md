# EXCEL-LISTBINDINGS · excel.listBindings

[Registered operation](../../../coverage/specifications.json#L667) under XL05. See [Appendix G](../../../coverage/expanded-plan.md#L2245).

An authorized person lists a scoped set of known bindings for their connected workbook. A granted agent can discover excel.listBindings without receiving the underlying selection.

## Observable result

Return chart ID, worksheet ID, local binding ID and roles only for owned records, in requested order. Omit absent or foreign identities without inventing a mapping. No history mutation.

## Boundaries

Require a host-approved workbook instance, known source IDs, exact revision, selection and current authority. A document setting never proves ownership. Enumerate only requested records, never disclose another instance or workbook values. Refuse duplicate IDs, mismatched structure and partial associations. Preserve the prior definition and all external links until someone explicitly authorizes a new destination. No external writes. Limit a page to 100 IDs and batch settings reads. Use the XL02 stable worksheet and binding contract. Platform owns verified identity, paging transport and revocation. Main verifies Excel save, duplicate, reopening, performance and actual Office lifecycle.
