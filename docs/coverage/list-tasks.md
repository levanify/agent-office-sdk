# DO-13 · Interactive list tasks

## Checklist and selection

The Paragraph panel should offer a task checkbox for a single body list item. Show existing tasks in document order with their list labels. Use the paragraph ID for each target, including repeated labels. Keep the task label and list counters independent of the completion flag. Display updates from collaborators, and keep the check linked to its paragraph across a family move and separate undo. Opening and cancelling the panel must not write anything.

Use a numbered parent and two nested items named Confirm. Make the parent a task and mark only child 1.2 complete. Move the family below a plain note and verify that the same item remains checked there. Undo the move and verify both child states again. Reopen the editor and confirm that completion was saved.

## Agent contract

Expose the existing document.setList checked option and read its task object through installed SDK, HTTP and MCP. Preserve object replies without tasks, require a boolean checked flag and a string label for any reported task, and reject malformed metadata at the typed reply boundary. Inspect both sibling IDs, checkbox states and fallback characters. Exercise a retried edit, a stale edit, a denied writer and an unrelated tenant. Keep actual payloads private and compare normalized observations only. Separate browser and transport evidence from native Word and measured performance.

## Focused evidence

On `04790c0a`, the original loose schema [accepted a string as the completion flag](evidence/do-13-04790c0a-red.json), while the service refused its own document object's undeclared task field. The optional typed field in `a87332b3` fixes both directions and retains older objects without task state. At that point the browser reached the Paragraph panel and still found no tasks. A separate [keyboard check](evidence/do-13-2ee8b582-red.json) found no Make a task control at `2ee8b582`.

The new Paragraph panel at `177b9866162d39a304c0782680163192a6709a79` renders list labels and actual checkboxes. Ten focused checks passed with 86 assertions, including both browser cases, the existing checkbox export and undo checks and the typed reply boundary. The [integration report](evidence/do-13-177b9866-integration.json) links [24 independently checked observations](evidence/do-13-177b9866-observations.json). An initial comparison used a read-only MCP session, which leaves edit off the tool list. The corrected test verifies that restriction directly, then compares three clients with viewer access to the same kind of file. All refused the edit and left revision four unchanged.

Native Word verification, measured performance and combined execution remain open. The service owner must reconcile the optional fetch response field with the shared contract and other registrations before integration.

The DO-25 changes to the shared paragraph reader and reply schema required a fresh comparison. The [new run](evidence/do-13-35d32ef1-integration.json) on `35d32ef1` matched [all 24 observations](evidence/do-13-35d32ef1-observations.json) and the existing browser and reply tests passed. The earlier report above remains the historical DO-13 result.
