# C01, C09 and GATE-527 · React connection compatibility

Compile the current public React declarations against the protected 2026-12-19 consumer contract. The new `Office` type must satisfy the existing type and `useOffice` must remain assignable to its published signature. An application can still provide an existing connection factory to `Office.join`. Internal caller tracking must not add a mandatory method to instances supplied through that factory.

Check the full public entry and all reachable component types with the original declaration comparison. Do not rewrite old declarations, change the comparison relation, relax parameter checking or discard any other diagnostic. The consumer must require no new imports, type assertions or adapters.

Preserve the lifetime of the initiating caller across edits, imports, transport waits, compatibility retries and pending approvals. A changed caller must receive none of the previous caller's results. A closed connection must still settle outstanding operations, and a live caller must retain the existing success behavior.
