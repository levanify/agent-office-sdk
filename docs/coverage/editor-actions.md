# T12 • Editor actions

[The original requirement](../capabilities.md) asks for agent and application access to operations a person can perform on a file. Review the three Office editors at 8a3a716c. A menu or keyboard command can open a dialog or side panel with several file operations. A display flag allowing a reader to open the panel does not decide whether the panel can write.

## Acceptance

- Account for each named command in Sheets, Decks and Docs. Maintain explicit decisions for selection, navigation, local display, clipboard, history and read-only commands. A control that opens an editing surface must name the resulting file operations.
- Compare command names, availability hints and directly invoked edit constructors to the actual source. Check editor edit constructors and shared chart operations against public registrations. Account separately for operations invoked by controls outside the named commands.
- Use the public artifact type to look up each operation, run a valid request on a prepared file, save and reopen it. Confirm that undo can recover the prior artifact. Validate the public action and its read mode for inspection and history. A local screen action must not introduce a public file write.
- Reject an unclassified command, a stale mapping, a missing edit, a misleading screen-only declaration or an unrecognized command shape. A new registered operation needs review even when no command uses it. Exercise these failures with controlled variations of the input to the checker.
- Leave transport discovery and exclusion of person-only account settings to the separate service review. Keep the editor source review, actual command execution, individual browser interactions and native Office evidence distinct.

## Review on b73723fd

The [command manifest](../../packages/checks/src/contracts/editor-actions.data.ts) maps every name to one or more public operations. The [source inspection](../../packages/checks/src/contracts/editor-actions.ts) reads the command objects, named toolbar buttons, edit availability hints, literal edit objects and calls to imported edit constructors. It also checks the shared chart panel. It does not import private editor modules.

| Editor | Named commands | Local screen commands | Distinct edits used by controls | Registered edits exercised |
| --- | ---: | ---: | ---: | ---: |
| Sheets | 104 | 5 | 75 | 76 |
| Decks | 72 | 5 | 53 | 55 |
| Docs | 77 | 4 | 57 | 58 |
| Total | 253 | 14 | 185 | 189 |

All editors select everything and zoom in or out locally. Sheets also navigates to the adjacent sheet. Decks can select a table and fit the slide. Docs resets zoom. Only the corresponding local calls may occur in these handlers. The workspace provides rename for all three file types. Decks duplicates a chart with copyShapes. The separate copyChart edit remains available to agents. These four public registrations are exercised along with the 185 used by editor controls.

An operation that opens a dialog includes the edits available on submission. The manifest groups other controls such as sheet tabs, drawings, notes, slide ordering, model settings and the shared chart panel separately. A clipboard read maps to retrieving content. The clipboard belongs to the person. Paste and cut map to the resulting writes. Redo uses the public undo operation on an undo change. A personal filter uses an object read. The tab's saved filter choices remain local.

The [five T12 cases](../../packages/checks/src/contracts/editor-actions.test.ts) passed with 1,187 assertions, strict server types, repository checks on the changed sources, Bun lint, Oxlint and formatting. Each file edit uses a real fixture, the public edit action input and the registered operation schema. Each saved artifact is reopened and compared through its public reads, then undone and replayed from serialized history. The presenter case checks all 12 local command kinds against session input, including the requirement for a session on send and explicit permission on start. Existing E12, D12 and W01 control checks still apply.

## Evidence boundaries

The manifest is a reviewed mapping. Static use of a constructor cannot establish that every conditional button is reachable or that an indirect helper always chooses the intended arguments. The registry tests use valid prepared operations independently of the graphical interface. No click-through or visual result is inferred. The Checks panels map to file reads. Exact equivalence of all displayed diagnostic lists still needs comparison. Presenter control requires a person to enable sharing. The session case exercises input validation only. It does not establish live authorization, delivery or native slideshow output. Keep T12 service discovery, account-setting exclusions, browser evidence and release qualification separate.

The first structural audit required a separate ACTION-SESSION behavior case. Four existing D12 cases passed in this worktree. The [presentation session](../../packages/deck/src/editor/presentation-session.test.ts) exercises slide movement, stale commands, drawing and timing. The [remote show](../../packages/deck/src/editor/remote-show.test.ts) exercises delivery and withdrawal using a controlled channel. Their fingerprints are bound separately from the schema test. The live service check still belongs to the combined run.
