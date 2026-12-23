# A04 and A11 edit targets

The [original requirements](../capabilities.md#tests-every-edit-gets-automatically) apply to edit commands. The review baseline is b0078251c9b112b32cfa6cfd46cf2e6b4c048ec9. Count the registries separately. A command that creates its own item can still have an existing target, such as a parent, slide or insertion point.

## A04 • Address stability

Prepare an edit on one copy and deliver its recorded steps to a second copy after an independent author has inserted an item before its target. Compare the resulting file to a third copy on which the author inserted first and the edit was freshly requested using the adjusted address. Keep new IDs deterministic and distinct between the two authors. Use actual rows, columns, sheets, slides, shapes and paragraphs. Choose explicit addresses for commands that also support global changes. A whole-file operation without a place has no A04 insertion obligation.

## A11 • Invalid targets

Exercise a successful control. Substitute a missing target and a reference from another file. Check that the caller gets a refusal and that the file retains its previous state. File-local names and numbers are interpreted in the current file. Use foreign references absent from the destination. An explicitly authorized source for a copy or live link is a different operation.

For each list of edit targets, send an otherwise valid request naming the same item twice. Reject the duplicate as invalid before writing anything. Use different spellings of the same target when possible. Resolve the actual identity first. Do not apply this rule to ordinary repeated data, such as two equal values in different cells, or to two separate commands in a batch. Include repeated table rows and columns, places for text replacements, links, shapes, citation paragraphs, list items, tracked changes, unlocked ranges, print areas and page breaks. Keep the public input shapes and recorded history unchanged.

Check the current registry against the inventory on each run. A new or unclassified edit requires review. Focused engine checks do not establish transport, native application or release qualification.

## A11 • Repeated selections

The [39 controls and refusal checks](../../packages/checks/src/contracts/repeated-targets.test.ts) cover 37 Office commands. Three cases distinguish repeated print areas, row breaks and column breaks in setPageSetup. The isolated test revision 016b4e00 showed 20 passing controls and 19 failures across 17 commands. The failures applied the selection because resolution collected the same ID again or silently merged repeated entries. At b7133570 all 39 cases passed, including byte-for-byte unchanged files on refusal. The focused source checks and engine types passed. Each red assertion is retained under evidence with the 016b4e00 suffix and the associated command or shared feature ID. Shared references do not represent additional failed runs.

## Inventory and review

The automated inventories compare the sorted names including multiplicity with each public edit registry. Adding, deleting or renaming an edit requires classification. Each addressed command has a valid control, a missing target and a target valid in the source but absent in the destination. Each also exercises insertion, with the conflict and PDF qualifications below. The count is by registered command in a file type. Commands common to different file types have separate controls.

| Registry | Commands | Addressed | Without an existing file target |
| --- | ---: | ---: | --- |
| [Sheets](../../packages/checks/src/contracts/office-targets.test.ts) | 76 | 72 | rename, setCalculation, recalculate, protectWorkbook |
| [Decks](../../packages/checks/src/contracts/office-targets.test.ts) | 55 | 53 | rename, setPrintMaster |
| [Documents](../../packages/checks/src/contracts/office-targets.test.ts) | 58 | 57 | rename |
| [Boards](../../packages/checks/src/contracts/other-targets.test.ts) | 33 | 27 | addFrame, insertPicture, drawStroke, insertDiagram, importFlow, importDiagram |
| [Records](../../packages/checks/src/contracts/other-targets.test.ts) | 19 | 18 | createTable |
| [PDF](../../packages/pdf/src/file/page-targets.test.ts) | 2 | 2 | None |
| Total | 243 | 229 | 14 |

The Office inventory groups commands by the field targeted for refusal. The Board and Records inventories list the fixture, bad selection and any repeated selection beside the name. In addition to the 39 Office duplicate cases, nine Board and seven Records commands have repeated or self-referential selections. Separate controls reject repeated field IDs during table creation, repeated or absent participants during diagram creation and an unavailable picture upload. A single-target command has no selection list to repeat. A PDF outline may contain different bookmarks to the same page.

### A04 findings

For Office files the comparison is between complete saved snapshots after delivery of the serialized command and after a fresh request at the new location. A section change on a previously unsectioned presentation gets an extra check through a written and reopened PPTX. The boundary must stay on the original slide. A peer slide outside the original range does not need to acquire the default section that a fresh request would create.

The Board and Records checks insert a frame or record first. Changes to the sibling order invalidate stackFrame. Changes to the outline invalidate moveRecord and collapseRecord. Rewriting placement also invalidates a pending deleteRecord because it protects the complete row. Each of those four checks requires changed_since, identical saved bytes on refusal, a successful fresh request and the correct identities in the reopened file. A separate insertion before an existing record without rewriting placement proves that a recorded deletion goes through directly and keeps the new row.

PDF has no public insert-page edit. The insertion test takes destination IDs from a real PDF and exercises the registered prepare, confirm and apply operations with a prepended page in the model. A11 uses public PDF drafts, checks history and compares saved bytes.

### Limits

Coverage is per command with one or more concrete selections. It does not enumerate every optional parameter, every permutation of concurrent changes or every legal range overlap. Foreign targets are tested using disjoint files. A local address that happens to exist in both files still names an item in the current file. Tenant isolation requires separate authorization evidence. The review covers engine behavior and selected file round trips. It gives no credit for a browser, transport, native Office, independent performance or full release run.

The 16 inventory and supplemental cases passed on the sources committed at 00af40f3, together with strict server types, the 21 repository lint rules, Bun lint, Oxlint and formatting. The [39 repeated-target cases](../../packages/checks/src/contracts/repeated-targets.test.ts) remain independently identified. The combined review lists eight A04 cases and 47 A11 cases. The full development run and the review bindings on the integrated revision remain separate coordinator checks.

### W01 and A11 · Document replacement scopes

DO-06 and CMD-DOCUMENT-REPLACE-TEXT have two existing public obligations. The retained [styled replacement](../../packages/doc/src/read/replace-runs.test.ts) passes an identical search expression twice and requires one pass over each match. The [target check](../../packages/checks/src/contracts/repeated-targets.test.ts) passes a paragraph address and a different permanent ID spelling for that address. It requires an invalid result and unchanged bytes.

Treat the document search filter as a union of distinct literal expressions. Resolve each distinct expression against the original revision. Refuse different expressions resolving to a single identical target, even if one of those expressions repeats. A repeated literal must never cause a second pass over new text. Preserve the existing 500-entry input bound before normalization, one undo step, redo, style runs, unrelated paragraphs and the original file format. This rule is specific to the existing document replacement filter. Keep the other target refusal checks unchanged.

The original W01 case failed at 29109f8e. The [isolated expanded case](evidence/do-06-f7a9367d-replace-scope.json) failed on the nonadjacent literal repeat after nine checks of invalid inputs and unchanged state. At fdd56c0f all 35 document read cases and 39 target cases passed, including the prior styled replacement, both orders of the alias conflict, the entry bound, and undo and redo.
