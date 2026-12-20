# Workstream integration cycle

Main owns the local integration branch, common APIs, verification, registries and release decisions. Preserve each submitted branch, commit ancestry, regression and original result. Keep the existing worktree directories and session map. Never switch a worktree while a session or check is writing in it.

## Current sequence after round 16

Finish the integration and verify local main first. Keep the feature branches idle. The owner has placed a dedicated Bun 1.5 migration between this integration and the next feature batch. Only create feature branches from the updated main after the migration has been merged and verified. Keep the validation records for both baselines.

## Repeat until the release ledger closes

1. Before launching work, take the exact local main commit whose complete development check passed in a clean tree. Require both the integration check and the check on main against that SHA. Keep the results for each in separate logs. A previous passing revision or a clean structural check alone is insufficient. Keep release, native Office and owner holds separate from the development decision.
2. Confirm all active submissions are ancestors of that baseline. Preserve outstanding edits on their prior branches before switching, including local dependency updates and work not in the submitted SHA. Review any generated lockfile changes against the combined lock. Never reset or silently stash changes. Six is the maximum. Only restart sessions with actionable work on a fresh codex/ branch per active session from the one verified commit. Reuse their existing folders, update the local branch bindings and verify each starting SHA before assigning work. Keep a record of the round, worktree, branch, baseline, owners, task IDs and test budgets.
3. Assign one small, coherent and testable batch per active session. Balance finishing a partially implemented capability across its applicable interfaces with new work. Consult the ownership register, current coverage gaps, cross-product dependencies and review capacity. Require specifications and failing cases before changes, then passing focused checks, review, evidence and one exact handoff revision per session. A checkpoint does not establish a complete capability.
4. Share the workstation. Keep one focused worker per job. Check memory pressure, load and disk space before scheduling. Serialize expensive and native Office checks. Use isolated test databases, temporary files and synthetic data. Release idle test processes owned by this round. Never stop an unrelated process or an active verification.
5. On receipt of the active handoffs, without waiting for any idle session, freeze the SHAs. Validate code, test, fixture and first-failure records against Git. Review shared changes and conflicts. Merge exact commits without squashing on the isolated integration branch. Keep all tests and retained evidence. Reconcile public contracts, owner and parent mappings, dependency locks, histories and capability records. Recheck each merged behavior, resolve regressions at their cause and rerun invalidated evidence.
6. Run the complete development check against the clean combined revision. Record exact SHA, result, test totals and log. Promote only a passing descendant of the unchanged local main by fast-forward. Verify the resulting clean main with the complete check again. On failure, repair and reverify before any new batch. Reconcile the per-ID progress ledger and start step 1 immediately without waiting for routine decisions.
7. Repeat until every applicable requirement of all 406 roadmap IDs and their children is verified. Record external blockers precisely and continue independent work. Preserve approved exceptions, protected answers and genuine owner decisions. A release remains on hold until all required evidence is accepted. No publication or deployment is part of this workflow.

## Eligibility at every boundary

Separate a finished batch from a completed workstream. Check remaining assigned IDs and every applicable child, surface and release requirement before recording completion. Leave completed workstreams idle. Reopen one only for a concrete dependency, regression or outstanding requirement. Track external blockers and their exact resume conditions. Resume blocked work once actionable. If no local work is possible, report the open requirements and blockers. Never create empty batches to fill capacity.

## Resuming after interruption

The main checkout holds the private session map, handoff manifest, logs, and baseline checks in the ignored .local/coordination directory. The verification checkout keeps its own isolated test logs. Inspect the actual check process, working tree and commit before resuming. Reuse a live check, reject results from a different revision, and resume an incomplete round without recreating branches. Keep machine-specific paths, credentials, thread IDs and native artifacts outside version control.
