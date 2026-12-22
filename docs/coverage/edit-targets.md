# A04 and A11 edit targets

The [original requirements](../capabilities.md#tests-every-edit-gets-automatically) apply to edit commands. The review baseline is b0078251c9b112b32cfa6cfd46cf2e6b4c048ec9. Count the registries separately. A command that creates its own item can still have an existing target, such as a parent, slide or insertion point.

## A04 • Address stability

Prepare an edit on one copy and deliver its recorded steps to a second copy after an independent author has inserted an item before its target. Compare the resulting file to a third copy on which the author inserted first and the edit was freshly requested using the adjusted address. Keep new IDs deterministic and distinct between the two authors. Use actual rows, columns, sheets, slides, shapes and paragraphs. Choose explicit addresses for commands that also support global changes. A whole-file operation without a place has no A04 insertion obligation.

## A11 • Invalid targets

Exercise a successful control. Substitute a missing target and a reference from another file. Check that the caller gets a refusal and that the file retains its previous state. File-local names and numbers are interpreted in the current file. Use foreign references absent from the destination. An explicitly authorized source for a copy or live link is a different operation.

For each list of edit targets, send an otherwise valid request naming the same item twice. Reject the duplicate as invalid before writing anything. Use different spellings of the same target when possible. Resolve the actual identity first. Do not apply this rule to ordinary repeated data, such as two equal values in different cells, or to two separate commands in a batch. Include repeated table rows and columns, places for text replacements, links, shapes, citation paragraphs, list items, tracked changes, unlocked ranges, print areas and page breaks. Keep the public input shapes and recorded history unchanged.

Check the current registry against the inventory on each run. A new or unclassified edit requires review. Focused engine checks do not establish transport, native application or release qualification.
