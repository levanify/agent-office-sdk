# SH-59 • Shared inline scales

An editor or agent can bind a range of sparkline targets to rows or columns, then change just one source while keeping the same shared scale. Under setSparkline, shared set to true on a target or subset already in one compatible shared group retains that membership. The untouched peers continue to use the same bounds as the changed trend. A source edit leaves other target bindings and unrelated groups alone. Keep an imported group's matching appearance, including its theme when the color is omitted.

Share only when every affected cell belongs to the same existing group and the displayed settings agree. Do not merge distinct surrounding groups or silently change peer styles. A new destination or changed style creates its own group as before. Disabling shared for a cell makes its scale independent. A null source still removes the targeted sparkline. Respect source and destination bounds, cell-format permissions and existing command limits.

Check the Office group and source formulas in exported XLSX and after reopening, with gaps and all three plot modes. For line and column trends, changing the maximum of one member must rescale its unedited peer. Undo and redo must restore the previous binding and chart behavior. Use the browser dialog with an agent-created group, verify its readback and exported group and check that a viewer cannot change it. Desktop Excel verification and release qualification require separate evidence.

## Shared scale comparison

At `360bc64e`, the [workbook line](evidence/sh-59-360bc64e-line-red.json), [reopened columns](evidence/sh-59-360bc64e-imported-red.json) and [browser](evidence/sh-59-360bc64e-editor-red.json) all saved two groups instead of one after a source-only edit. The editor still showed sharing enabled. The command had allocated a new group on every application.

At `6a5ea0a2`, the [workbook cases](../../packages/checks/src/engines/shared-inline-scales.test.ts) confirmed one group for matching settings and a new group for a different color. Changing a member's source maximum changed its untouched neighbor's rendering. Undo, redo, XLSX reopen, imported columns and win-loss plots, explicit detachment and removal were also checked. The [browser](../../packages/checks/src/beside-chat/shared-inline-scales.test.ts) edited an MCP-created group, preserved one XLSX group and reported the new binding over HTTP and MCP. A viewer could not apply the command.

The five focused suites passed 20 cases and 114 assertions including the older inline trend and workbook file cases. Strict engine, browser and server types, scoped lint, formatting and isolated host cleanup passed. This verifies compatible membership retention. Installed-client retry, native Excel rendering, measured performance and release checks remain separate.

## Client comparison

At `45e8354e`, the [installed client, HTTP and MCP](../../packages/checks/src/server/shared-trend-clients.test.ts) each checked two independent column groups. Changing the second trend's source and retrying it retained the two groups and advanced one revision. An edit covering one member from each group created a separate group and left the two untouched peers independent. Undo restored both memberships. Removing and restoring one target recovered the inspected source. A stale write, mismatched source shape, viewer update and another organization's read were refused.

The comparison passed 78 assertions. Server strict types, scoped lint, formatting and isolated cleanup passed. The SDK installation used local archives. Native Excel and full release evidence remain open.
