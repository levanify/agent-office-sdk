# POWERPOINT-REFRESH · powerpoint.refresh

[Registered operation](../../../coverage/specifications.json#L681) under XL06. See [Appendix G](../../../coverage/expanded-plan.md#L2245).

Replace only the image fill of the approved bound shape from a reviewed PNG. Keep the rest of the slide unchanged.

## Observable result

Confirm shape, selection, binding and PNG. Exercise repeated requests and revocation. No implication of native data editability.

## Boundaries

The approved command is a one-use capability bound to a verified tenant, principal, document instance, revision, selection, request ID and expiry. The local editor sees the exact action before granting it. The agent discovers only that operation. Require current edit authority at dispatch and immediately before Office mutation. Reject other command IDs, stale inputs, wrong instance, read-only access, disconnected or revoked providers. Coalesce a duplicate while in flight. Return the same result for the same command within the live session. Do not retry a lost host acknowledgement automatically. Keep only a bounded activity record and no credentials in workbook storage.

Use the adapter's bounded reads. Never publish, contact another tenant or retain an Office proxy outside its request. Check the actual saved artifact on native clients through main. Platform must authenticate callers, persist idempotency across reconnect, provide live SDK, HTTP and MCP discovery, and coordinate compensation for interruptions. Simulated host success covers only the local command implementation.

## Additional regression

Host authority time must never move backwards during a grant. Revoke discovery and prevent subsequent reads or writes if a provider returns an older timestamp, including a time still inside the original interval. Use one monotonic observation per approval, with no global clock.

## Image integrity before a host write

Accept a base64 PNG up to 3 MB. Apply the public Draw image dimensions and pixel limit and check [PNG chunk framing](https://www.w3.org/TR/png-3/#5Chunk-layout) locally. Require a complete signature, one leading 13-byte header, contiguous nonempty image data in total, valid chunk lengths and checksums, and an empty final trailer without extra bytes. Reject truncation, a damaged data chunk, misplaced framing, excessive dimensions, invalid base64 and extra data with a safe message. Validate a proposed PowerPoint command before approval and the direct host path before a fill. Validate a rendered Excel image before creating settings, a pending journal or a shape. A valid payload reaches only the selected object unchanged.

Use bounded linear work on the compressed bytes. Do not decode the pixel stream or re-encode the image in the adapter. The operating host must still support and decode the given pixel format. Compare exact bytes for a valid synthetic PNG in both hosts. Check corrupt variants and confirm zero mutations, unchanged bindings and no extra objects. Native rendering, persisted image appearance and undo remain separate. No credentials, images in activity logs or publication.

## Verify the bound slide

A presentation can contain shapes with the same numeric ID on different slides. Resolving a binding must establish both the intended shape and its parent slide. Check the binding's unique key, the current slide, the one selected geometric shape and the bound shape's parent before setting its fill. When the host returns a separate shape proxy, require parent-slide support. Never infer the parent from a shared name or shape ID. A reference to the selected shape itself identifies that same object within a request. A contradictory parent always blocks the change.

Batch the parent ID with the bound shape properties and recheck the current selection at that synchronization. Refuse a changed slide, a changed shape, duplicate binding keys, or an unverified separate object. A missing binding still requires explicit repair. Do not disclose other slide content. Verify matching and colliding IDs, a slide change during lookup, unavailable parent access, ambiguous bindings, a valid independent proxy, and local grant execution. No mutation before all checks. This does not replace native Office verification or the platform's authority check.

## Recheck the list during lookup

Use the [PowerPoint repair identity checks](POWERPOINT-REPAIR.md) through the final shape lookup. Reject a duplicate or removed binding even if the previously loaded shape proxy and current selection still agree. Preserve existing fills on refusal. Only a verified binding can receive the reviewed PNG.
