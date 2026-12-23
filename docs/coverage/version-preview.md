# Saved document and deck previews

## DO-59 and SL-53

A person with editing rights can inspect the stored structure of an earlier document or slide deck before deciding whether to restore it. An agent can do the same through the existing typed fetch and restore actions on the installed SDK, HTTP and MCP. Selecting a preview must never write, lock, publish, or silently switch the current revision. This supplements the history and difference views.

| Capability | Input and saved result | Check after recovery |
| --- | --- | --- |
| DO-59 | A document ID and historical revision identify its outline, including the recorded section sizes and paragraph counts. | Restore a section arrangement with a note. Check the note reference, text and section boundaries in the stored Word package. Reopen the intervening revision and verify that its later content remains accessible. |
| SL-53 | A deck ID and historical revision identify its slides, in their original order with their saved titles. | Move a slide, inspect the earlier sequence, restore it and verify the saved PowerPoint order and speaker notes. The intervening order must still be available. |

The History menu offers a preview only for earlier versions and only to editors. Show the selected version number and saved outline in source order. Bound each request to 100 entries. If a cursor is returned, make the next page available without changing the requested revision. Never substitute a current outline for a missing version. A failed or mismatched read must not offer a restore from that preview. Back and close cancel without writing. Workbook range previews and cell history remain available only on workbooks.

Restoring requires a separate confirmation. The request uses the current revision observed when opening the preview. A later conflicting edit must cause a refusal without discarding the new work. Successful recovery appends one revision, retains author history and supports retries with the same change ID, undo and redo. Reject invalid targets, disallow historical reads or writes for viewers and hide existence across tenants. Use existing access checks, file identities, history limits and package serializers. No schema migration or new public action is required.

Test the editor on both kinds, the three client paths, database reopening, saved packages and the existing workbook flow. Native application reopening, applicable performance budgets and release qualification remain separate checks.
