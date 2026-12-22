# DO-13 · Interactive list tasks

## Checklist and selection

The Paragraph panel should offer a task checkbox for a single body list item. Show existing tasks in document order with their list labels. Use the paragraph ID for each target, including repeated labels. Keep the task label and list counters independent of the completion flag. Display updates from collaborators, and keep the check linked to its paragraph across a family move and separate undo. Opening and cancelling the panel must not write anything.

Use a numbered parent and two nested items named Confirm. Make the parent a task and mark only child 1.2 complete. Move the family below a plain note and verify that the same item remains checked there. Undo the move and verify both child states again. Reopen the editor and confirm that completion was saved.

## Agent contract

Expose the existing document.setList checked option and read its task object through installed SDK, HTTP and MCP. Preserve object replies without tasks, require a boolean checked flag and a string label for any reported task, and reject malformed metadata at the typed reply boundary. Inspect both sibling IDs, checkbox states and fallback characters. Exercise a retried edit, a stale edit, a denied writer and an unrelated tenant. Keep actual payloads private and compare normalized observations only. Separate browser and transport evidence from native Word and measured performance.
