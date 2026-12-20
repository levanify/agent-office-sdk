# ACTION-EDIT

[Registered edit action](../../../coverage/specifications.json) · [WORK-K1](WORK-K1.md) · [T03, T13, T21](../../../capabilities.md)

## Purpose and interface

A user or agent may choose to edit the exact main file revision inspected, even if a subsequent edit touched a different place. Add one optional boolean, `exactRevision`, to the existing edit action. Supply the file ID, baseRevision, request, seen tokens, changeId and batch as today. A successful operation returns the same change, revision, affected places and approval information. A refusal must not write the valid prefix, emit a commit or create a draft.

## Transaction and isolation

For true, within the service save transaction compare the requested revision to the authoritative revision of the opened main file. Refuse any mismatch with changed_since, including a future revision. Keep role, deletion, request ownership, seen checks, engine guards and approval gates. A matching revision grants no authority. Never disclose the current revision to an unauthorized caller. Do not apply this option to folders, workspace edits, file renames, new drafts or existing draft branches. Return unsupported for those combinations. Non-boolean input is invalid.

## Persistence and compatibility

False and absent preserve normal conflict detection and rebasing. Never silently drop the precondition during older-server negotiation. A committed operation replayed under its original change ID still returns the committed outcome, even after later writes. Use the existing durable ledger and undo path. No additional reads, schema migration, unbounded history scan or engine changes. A constant-time comparison uses the existing save lock.

## Acceptance

Read a range via HTTP, change an unrelated cell from a second editor, then send an opted-in write through MCP. Repeat in the opposite direction. Check unchanged history, ordinary rebase, invalid and unsupported combinations, access denial, exact success, idempotent replay across clients and undo. Force an intervening write immediately before chat's HTTP edit and check its visible refusal. Main owns the core contract digest and action registry updates.
