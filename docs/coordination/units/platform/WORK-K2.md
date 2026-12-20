# WORK-K2 · Installed file providers

[Registered requirement](../../../coverage/specifications.json) · [Plan lines 205–213](../../../coverage/expanded-plan.md#k2--register-capabilities-by-file-type) · [T13, T20](../../../capabilities.md)

## Discover installed kinds

A host can serve a subset of the supported products. A person using a client generated from the HTTP description and an agent using MCP must see the same available types before creating a file or filtering search results. Use the authenticated capabilities read for per-file access and the operation schema. A provider's presence grants no access.

Given a registry of installed providers, project the existing create and search input type choices in core order, with folder last and always present. Preserve required create type and optional search type, other input constraints and strict validation. Give the installed kinds in the capabilities ID hint and create description. Preserve the complete default HTTP description. Keep the standalone Contract inputs usable without an installation. Clients that know a previously installed kind still get unsupported on an unavailable create or capabilities read. Unknown kinds fail action validation on create. Preserve search behavior for old requests and retained data.

The HTTP description and MCP tool list must agree for a document-only host, including read-only search. Do not advertise create or edit to a read-only agent. Verify folder creation, creation of a real document, a supported edit, refusal of another product's operation, a read through the other transport and export of the resulting document. Recheck all default kinds, input endings and pre-creation operation discovery against file-specific access. Verify a separate registry cannot change the default catalog.

Descriptions contain public registration metadata only. Never open or scan a file, persist access or allocate a new change for discovery. Project schemas within the existing description request, bounded by the supported kinds. No worker, migration, new route, action version or recorded edit change. Preserve access, approval, replay, recovery and generation rules. Keep unauthorized tenants isolated.

Core owns the supported kinds, action validators and format manifest. The service owns installation and descriptions. The three existing engines supply their implementations. Main coordinates compatibility, archive, browser import isolation, database registration and client negotiation before any additional kind is enabled. This slice does not register PDF, boards or tables.
