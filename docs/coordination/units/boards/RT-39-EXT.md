# RT-39-EXT · Detail pages completion

[records.detailLayout.extension](../../../coverage/specifications.json) belongs to RT-39. view-driven fields → custom detail layout

## User and agent contract

Allow an explicit version 1 custom detail layout to group ordered visible fields under unique section labels. Verify custom order independently of the grid order, restore both through the view document and refuse duplicate or ungranted fields.

## Acceptance and integration

Configure a record detail panel and verify its field order follows the view. Verify the full extension. view-driven fields → custom detail layout The host supplies a versioned view definition separately from the table and the current table role and row and field grants. Validate every visible column before materializing rows. Keep one session's layout and anchor independent from all others. Use the current authorized projection at every read and gate cell edits with the core revision. Refuse stale writes, hidden targets, repeated or malformed fields, oversized windows and unknown section versions. Never infer row access from a cursor. Preserve layout definitions in versioned view JSON owned by the caller and keep scroll and selection transient. Reopen on a permitted session with a fresh anchor. Build one row index per window request and cap rendered cells by requested rows and columns. No external assets or remote calls. Main aggregates evidence and platform owns UI and grant integration.
