# Conditional record highlights

## RT-34

For a table object read, a recordGrid may provide one to 64 ordered rules. Each combines a #RRGGBB color and a typed record filter in when. Evaluate against authorized, visible fields. Reject malformed colors, incompatible values, hidden references including nested clauses and attempts to apply grid rules directly to individual records. Emit record.highlight with color and one-based priority only on matching rows. The first match wins. Bind page continuations to the rules and current revision. Preserve filtering, order, groups, frozen columns and projected text.

Allow a browser user, including a viewer, to apply, edit, prioritize and remove rules in a private view. Identify the winning rule in text for assistive technology. Refresh styles on live edits and undo. Remove conditions when hiding a referenced column. Avoid retaining conditions with data values in browser storage. Switching to another open view preserves the original view during the session. Other sessions and exported records remain unaffected. Color changes alone create no new file revisions.

Verify UI behavior against real records and compare installed SDK, HTTP and MCP operations with nullable flags, nested conditions, refusals, stale cursors, edit, retry, undo and independent reopen. Keep the existing dashboard grant and priority checks.
