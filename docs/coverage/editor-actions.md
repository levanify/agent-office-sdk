# T12 • Editor actions

[The original requirement](../capabilities.md) asks for agent and application access to operations a person can perform on a file. Review the three Office editors at 8a3a716c. A menu or keyboard command can open a dialog or side panel with several file operations. A display flag allowing a reader to open the panel does not decide whether the panel can write.

## Acceptance

- Account for each named command in Sheets, Decks and Docs. Maintain explicit decisions for selection, navigation, local display, clipboard, history and read-only commands. A control that opens an editing surface must name the resulting file operations.
- Compare command names, availability hints and directly invoked edit constructors to the actual source. Check editor edit constructors and shared chart operations against public registrations. Account separately for operations invoked by controls outside the named commands.
- Use the public artifact type to look up each operation, run a valid request on a prepared file, save and reopen it. Confirm that undo can recover the prior artifact. Validate the public action and its read mode for inspection and history. A local screen action must not introduce a public file write.
- Reject an unclassified command, a stale mapping, a missing edit, a misleading screen-only declaration or an unrecognized command shape. A new registered operation needs review even when no command uses it. Exercise these failures with controlled variations of the input to the checker.
- Leave transport discovery and exclusion of person-only account settings to the separate service review. Keep the editor source review, actual command execution, individual browser interactions and native Office evidence distinct.
