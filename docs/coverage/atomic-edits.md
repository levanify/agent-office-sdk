# A08 · atomic edits across public registries

## SDK-LOCAL-BATCH

Exercise every public edit of each Office engine, the Board engine, its smaller frame provider and Records. Bind the case set to the actual registries. An added command or unprepared example must fail the test. Submit a valid state-changing operation first. Confirm the target is reached after that operation, then refuse it and inspect the complete saved bytes, revision, notifications and history. Also apply the valid target and fail later in the batch to test its own reversal. Exercise a subsequent valid edit, undo and redo. Keep provider subsets separate from distinct edit counts. Local fixtures cannot certify an installed server or a network request.

## CMD-PDF-SET-BOOKMARKS and CMD-PDF-SET-LINK-TARGET

Expose `editAt(revision, edits)` on the public editable PDF draft for the two registered commands. Each typed item uses its edit name and the existing payload without the revision. One base revision applies to the entire request. Validate one through 1,000 commands and reject unknown fields. Apply ordered edits against earlier results in the same batch. Retain current role checks, target resolution, bounds, outline structure and strict revision refusals. Do not broaden the command list.

Reject a bad outline after a valid link and a missing link after a valid outline. Nothing from either attempt may leak to the current draft, saved file, revision, undo or redo. A changed batch creates one history step and one new revision. Retrying the same effective result against the earlier base must not apply it again. Reject a stale request that would change the current result. A net no-op preserves redo. A history step identified by its change must reverse and restore the entire group once even on retry. Check original bytes on undo and reopen the changed PDF to check both effects independently.

## Verification record

The development baseline was `b0078251c9b112b32cfa6cfd46cf2e6b4c048ec9`. The acceptance criteria were committed in `9113bc73`. On `eba0808a`, the first PDF assertion found the two single-edit operations on the public editor draft and no `editAt`. All four new tests failed. The two capability receipts retain that one shared discovery failure. The other three cases stopped at the absent method.

In `e4c500f1` the draft gained a typed batch method. It validates input, resolves and applies both commands against a private copy of navigation state, and publishes the net difference as a single reversible change. The same four tests passed on a two-page PDF. They check both refusal orders, history and revision stability, malformed and oversized batches, missing identities, editable roles, stale writes, no-op retries and reopening the saved output. Undo restores the original bytes. The two registered PDF commands define the scope. Other individual PDF draft methods remain outside this batch API.

The registry tests entered in `eb48055a` passed without changes to the shared engine. They use the first prepared example for each Office command and valid resolved targets for Board and Records. The guard inspects the changed snapshot while the valid prefix is pending, first refusing the target and then refusing the next operation after the target. A third request sends an unknown input field on the target. Each refusal must preserve the bytes, revision, change notifications and the prior redo entry. The harness reports the operation that fails.

| Registry | Commands exercised | Refusal requests |
| --- | ---: | ---: |
| Spreadsheet | 76 | 228 |
| Document | 58 | 174 |
| Deck | 55 | 165 |
| Board | 33 | 99 |
| Records | 19 | 57 |
| Frame provider, also included in Board | 5 | 15 |

The table covers 241 distinct commands across five registries and 738 requests including the frame subset. The two PDF commands bring the distinct command total to 243. This count describes the Command family in the coverage register. The original inventory of 241 capabilities has a different scope.

### Reproduction

At `423f56d53aeae0692451bb150d2aa6a47f889111` with Bun 1.5.0, run `bun run test --workers=1 packages/checks/src/contracts/atomic-batches.test.ts packages/pdf/src/file`. The five registry tests passed in 2.97 seconds and 67 PDF tests across 22 files passed in 536 milliseconds. The timings are from one focused run on a shared workstation.

All seven changed TypeScript files passed formatting and targeted lint including the 21 repository rules, Bun and Oxlint. The engine, browser and server strict type checks passed before the last test-only change from minimum to exact registry counts. Running `bun packages/checks/factory/expanded.ts` with the new claims reported 1,492 registered, 1,492 on hold and zero structural errors. Source digests on other PDF claims reflect their shared files. No additional PDF feature is qualified by that refresh.

The tests exercise local sessions and the public PDF draft. An installed SDK, server transaction, HTTP, MCP, agent or editor workflow, concurrent access, native interoperability and performance qualification require separate evidence. Combined development verification and all existing release holds remain with the coordinator.
