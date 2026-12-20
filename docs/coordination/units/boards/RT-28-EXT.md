# RT-28-EXT · Forms completion

[records.form.extension](../../../coverage/specifications.json) belongs to RT-28. host forms → embedded form editor and submissions

## User and agent contract

Users and agents revise a form by stable ID and observed version, replacing its label and ordered questions together. Return a new version only for a valid complete definition. Refuse missing required columns, duplicate keys, stale revisions and conditions on later questions. Show the revised visible labels and kinds on the create-only host, submit and verify the row through a separate editor session.

## Acceptance and integration

Submit a form through the host and trace the created entry. Verify the full extension. host forms → embedded form editor and submissions Core enforces editor role on the host's definition and submission commands. External guests receive a narrower interface with preview and submit only. The host resolves identity, artifact, tenant, publication, deployment audience, current time and expiry. It must revoke or rotate the publication when a grant or linked artifact changes. Check authorization before every preview, new request and duplicate. Never expose a session, row enumeration, hidden question metadata or resource identifiers through intake. Reject external person and file answers pending provider authorization. Keep the active definition in the version 1 base with a positive revision per form. Old version 1 forms open as before. Reopen and replay through core. Undo and redo use checked inverses, including the prior question order. Keep the public intake receipt store local to this host instance, outside document snapshots. It requires durable transaction integration for multi-process retries. One pass over the questions and schema per preview or submission. Validate policy inputs at runtime. No network, live identities, browser or native verification in this engine step.

## Typed question boundary

An editor cannot publish an unreachable condition by comparing a flag against a non-boolean display value. On external preview, reject malformed non-null answers using the same field rules as submission before exposing dependent questions. Permit unanswered required fields while previewing. Retain typed field IDs and the prior definition, revision and rows on refusal.
