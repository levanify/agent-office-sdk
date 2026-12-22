# SL-09 · Editable slide counters

Count all slides in their native order, including skipped slides. Display the same number in the rendered slide, its accessible text, its targeted field read and the saved field cache. Insert, move, duplicate, delete or restore slides and check every displayed value. Opening a full or clean presentation must retain live fields, surrounding text and the presentation's first number.

Retain the original setFooter controls. Add a deck-wide starting number and an editable label with one {n} field. Restrict field changes to the selected slides when provided. Reject missing or repeated addresses, an empty change, an ambiguous label and a start outside the supported range. Preserve ordinary dates, footer text, notes and other template content. Use field-specific undo, keep independent edits and return a review result for competing changes.

Verify the editor controls, installed SDK, HTTP, MCP, agent discovery, permission boundaries, restart and retry. Retain native PowerPoint and performance requirements as separate qualifications.

## Focused results

At `5ee4274b` the saved fields read 3, 1, 2 after slide 3 moved to the beginning. The format edit was missing. A [returned deck](evidence/sl-09-5ee4274b-copy-red.json) with a new first number of 17 reopened without that setting. An early downstream test assumed blank slides could never inherit numbering. The existing template builder copies the adjacent footer, so the inserted slide should inherit the format. The corrected case keeps that behavior. An independent reproduction at `cfdfefca` [read 3 instead of 25](evidence/sl-09-cfdfefca-read-red.json) after importing a first-number offset and moving two slides. It also [refused the change to zero](evidence/sl-09-cfdfefca-start-red.json).

Revision `d6396a29` shares the native field writer between setFooter and setSlideNumbers. The inspector, exported cache and rendered field use the current slide order. Read Slide numbers to see the starting number, each actual label, its format and whether it contains an editable field. A label contains one {n} marker and the deck-wide first number accepts 0 through 1,000,000. Supplying a null format removes numbering from the chosen slides. Undo changes just the affected content. The returned-file reader also takes over an altered first number. The final editor change at `2d61caf5` treats the format as the initial value of a draft that resets when its target changes.

At `2d61caf5`, 179 tests in 23 files passed with 1,699 assertions. Browser controls, editor undo and redo, file history, a clean copy and a full copy passed. Strict engine, server and browser types, lint and formatting passed. The [client comparison](evidence/sl-09-2d61caf5-integration.json) retains 102 [observations](evidence/sl-09-2d61caf5-observations.json). Separate runs refreshed SL-02, SL-03 and SL-05 through SL-08. Shared command inventories, native PowerPoint, performance and combined qualification remain open.
