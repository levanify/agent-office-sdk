# Workstream integration cycle

Main owns the local integration branch, common APIs, verification, registries and release decisions. Preserve each submitted branch, commit ancestry, regression and original result. Keep the existing worktree directories and session map. Never switch a worktree while a session or check is writing in it.

## First beta qualification

Source publication at `6fc28da9847abec3a84111da06d1ffd12ecc8c0f` completed the Bun milestone. The [V1 baseline](../coverage/v1.md) now governs the next work. Check all 241 original IDs and implement all 406 roadmap IDs, including dependent operations and evidence. Preserve the original split of 210 started and 196 formerly deferred IDs as history. Prioritize original validation alongside independent V1 repairs. Reuse shared prerequisites once across Boards, tables and PDF. Finish each small unit through verification before replacing it, recording any external dependency by ID.

The owner requests a GitHub beta prerelease after qualification. Do not bypass the complete release gate, tag incomplete work or deploy.

See the [second beta validation round](beta2.md) and [third beta validation round](beta3.md) for submitted revisions and unresolved checks.

## Continuous implementation for V1

On 22 December the owner replaced the per-batch full validation schedule. Keep eight independent implementation streams working while actionable V1 work remains. Preserve checks already in progress. Start the next full validation only after all in-scope functionality is implemented and combined on local main. This timing applies to instructions to run a full check after each change throughout the project. It changes no test, threshold, required evidence or owner decision.

1. Branch from a known stable revision. Record the exact starting SHA, worktree, branch, IDs, files and owner per stream. Keep historical baselines, handoffs and commits. Use a fresh codex/ branch when a stream needs a different baseline. Verify each working tree before switching. Never discard work or silently stash changes.
2. Compare the existing behavior and the specification for each assigned ID and child. Reuse shared prerequisites under one owner. Prioritize any functional gap in the 241 originals alongside all 406 active rows. Preserve the original-to-roadmap overlap.
3. Specify each unit before implementation. Commit a behavioral failure and retain its actual reason before repairing or extending the product. For existing working behavior, record the observed result. Require focused tests and regressions, affected strict type checks, lint, formatting, review and truthful evidence. Do not manufacture a failure or treat a passing case as a finished feature.
4. As soon as the focused checks pass, send an immutable handoff with the SHA, IDs, files, receipts, remaining work and exact external blockers. Continue directly to the next independent unit on that branch. The coordinator can integrate the submitted revision while the branch advances. A full check, main merge or main repeat is not a prerequisite for another assignment.
5. Reconcile each focused submission on the integration branch without squashing. Verify ancestry and source, test, fixture and receipt identities. Resolve conflicts, regenerate locks offline where possible and recheck affected behavior. Preserve all original comparisons. Flag stale proof for repeat and keep that ID on hold. Record specification, implementation, focused results, integration, full verification, native proof and release status separately.
6. Stagger resource-intensive jobs according to memory and CPU. Run one focused worker per job. Keep test databases, synthetic files and caches isolated. Stop only idle processes owned by the completed jobs. Reserve final performance, native Office and comprehensive release qualification for the combined build.

## One coordinated qualification

Require an implementation review of every active requirement and applicable child before starting. Count unresolved functional gaps separately from outstanding proof. Never count a blocked implementation as finished. Once implementation is complete, freeze the focused-tested integration commit. Confirm clean status, preserved ancestry and local main without any unexpected changes. Fast-forward local main to the exact combined revision. Record that main is awaiting qualification.

Run one coordinated comprehensive round on that clean main commit. Include the full engineering and test inventory, real artifacts, interoperability, independent comparisons, performance, packaging, rollback and all release gates. Repair defects, integrate the corrections and repeat the checks needed on the corrected main. Retain all failure and success logs by revision. Reconcile all 241 originals, 406 roadmap rows and applicable descendants. No customer release, public tag or deployment follows from the local merge alone. Preserve protected answers and all owner decisions.

## Eligibility at every boundary

Separate a finished batch from a completed workstream. Check remaining assigned IDs and every applicable child, surface and release requirement before recording completion. Leave completed workstreams idle. Reopen one only for a concrete dependency, regression or outstanding requirement. Track external blockers and their exact resume conditions. Resume blocked work once actionable. If no local work is possible, report the open requirements and blockers. Never create empty batches to fill capacity.

## Resuming after interruption

The main checkout holds the private session map, handoff manifest, logs, and baseline checks in the ignored .local/coordination directory. The verification checkout keeps its own isolated test logs. Inspect the actual check process, working tree and commit before resuming. Reuse a live check, reject results from a different revision, and resume an incomplete round without recreating branches. Keep machine-specific paths, credentials, thread IDs and native artifacts outside version control.
