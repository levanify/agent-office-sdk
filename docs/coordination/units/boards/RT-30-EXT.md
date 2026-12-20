# RT-30-EXT · Public intake completion

[records.publishForm.extension](../../../coverage/specifications.json) belongs to RT-30. host sharing → scoped external create-only intake

## User and agent contract

Allow authenticated external guests to submit through a create-only publication when both its audience and the deployment include guests. Check tenant, audience, time and subject again on use. Separate receipt keys by publication and subject. Verify an editor sees exactly the accepted rows after reopen, while the intake handle cannot list prior answers or reach an editor command.

## Acceptance and integration

Open a shared form only for an audience allowed by the deployment. Verify the full extension. host sharing → scoped external create-only intake Core enforces editor role on the host's definition and submission commands. External guests receive a narrower interface with preview and submit only. The host resolves identity, artifact, tenant, publication, deployment audience, current time and expiry. It must revoke or rotate the publication when a grant or linked artifact changes. Check authorization before every preview, new request and duplicate. Never expose a session, row enumeration, hidden question metadata or resource identifiers through intake. Reject external person and file answers pending provider authorization. Keep the active definition in the version 1 base with a positive revision per form. Old version 1 forms open as before. Reopen and replay through core. Undo and redo use checked inverses, including the prior question order. Keep the public intake receipt store local to this host instance, outside document snapshots. It requires durable transaction integration for multi-process retries. One pass over the questions and schema per preview or submission. Validate policy inputs at runtime. No network, live identities, browser or native verification in this engine step.

## Typed question boundary

An editor cannot publish an unreachable condition by comparing a flag against a non-boolean display value. On external preview, reject malformed non-null answers using the same field rules as submission before exposing dependent questions. Permit unanswered required fields while previewing. Retain typed field IDs and the prior definition, revision and rows on refusal.
