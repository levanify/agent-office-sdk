# C01, C09 and GATE-527 · React connection compatibility

Compile the current public React declarations against the protected 2026-12-19 consumer contract. The new `Office` type must satisfy the existing type and `useOffice` must remain assignable to its published signature. An application can still provide an existing connection factory to `Office.join`. Internal caller tracking must not add a mandatory method to instances supplied through that factory.

Check the full public entry and all reachable component types with the original declaration comparison. Do not rewrite old declarations, change the comparison relation, relax parameter checking or discard any other diagnostic. The consumer must require no new imports, type assertions or adapters.

Preserve the lifetime of the initiating caller across edits, imports, transport waits, compatibility retries and pending approvals. A changed caller must receive none of the previous caller's results. A closed connection must still settle outstanding operations, and a live caller must retain the existing success behavior.

## Focused verification

At `2d6f6d57`, `bun run test packages/checks/src/contracts/react-consumers.test.ts` reported two incompatible exports. Both comparisons reached the callback passed to `Office.join`. Its existing factories returned a connection whose `Calls` object lacked the newly required `caller()` method. Removing just that instance requirement in a private copy of the generated declarations cleared both errors.

Commit `137f2978` moved the lookup to a static function on `Calls` and kept the initiating caller checks. File opening and shutdown now live in `open-files.ts`. The protected declarations and comparison program were unchanged.

Running the same consumer case together with `packages/react/src/connection` passed 81 tests and 240 assertions across 15 files. Focused lint and strict browser and server type checks passed. The full contract comparison on this branch still failed with 63 breaks, down from 65, and 299 changes awaiting review. Neither React export was among the remaining breaks. GATE-527 remains partial pending independent integration and release evidence.
