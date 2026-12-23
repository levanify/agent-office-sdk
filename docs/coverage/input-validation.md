# Spreadsheet validation and dropdowns

## SH-24 and CMD-SPREADSHEET-SET-INPUT-RULE

A checked multi-cell write must judge custom formulas and dropdown sources against the proposed values together. A previously blank limit cannot make a new rule disappear. A replaced option cannot validate a stale choice. A failed paste reports every offending position, restores all cells and calculations and rolls back earlier edits in the batch. Cover direct entry, external paste, internal copying and SDK, HTTP and MCP writes with validation enabled. Preserve warning behavior for older unchecked writes.

Locate rules by their current cell regions, keeping disjoint fragments after replacing part of a rule. Removing a numbered rule cannot erase another rule. Check that undo restores an interactive dropdown, that moved formulas have the right base cell and that a second sheet can supply the list. Verify through actual workbook bytes and explicit cell inspection, including current bounds, severity, prompts and permitted choices. Keep rule details for authorized editors. Check protection, read-only clients, concurrent updates and retries.

## Inspecting input rules

An object read of `Sheet1!@rules` lists the input rules of one sheet in the order that setInputRule accepts under only. Each entry has its number, stable ID, current cell regions, kind, comparison, formulas relative to the first covered cell, blank handling, severity, prompt and message. An object read of `Sheet1!@rules:B2` resolves the first rule that covers that cell. It returns the bounds in effect now, the permitted choices, the values of a checkbox and whether the present content fits, breaks the rule, is blank or cannot be worked out. Say when choices are cut short. A cell without a rule returns no object. Respect quoted sheet names, pagination and existing page limits. Refuse malformed cell references and incompatible find, split, duplicate or private filter options.

Input rules can name lists on other sheets and hidden business limits. Return them to editors and owners only and refuse viewers and commenters with not_allowed. Keep the existing checkbox state in ordinary cell reads for every reader. A read-only connection of an editor can inspect. Another organisation cannot find the file.

## SH-25 · Typed checkbox values

A checkbox pair can hold text, a finite number or true and false, with a different type on each side. Toggling stores the exact typed value, so SUM and logical formulas recalculate. Text compares without regard to case, as before. Every other value matches by type and value. Report the state of each cell as checked, unchecked, blank or invalid beside the existing on flag. Content that only looks like a choice, such as the text 7 for the number 7 or the number 7 for the text 007, is invalid and a stop rule refuses it in a checked paste. Refuse pairs whose displayed forms are the same, because a list in Excel cannot tell them apart. The editor must not show blank and invalid content as unchecked, and must not replace a formula.

Write the pair as a list that Excel can offer. Keep the types in the ignorable metadata and read files without it as text. If the metadata disagrees with the list, read a regular list. Undo, redo, reopening and copies keep the types. In the rule form, a pair follows the same typing rules as a cell, so 1 is a number, TRUE is a logical value and '1 is text. Dates, percentages and other formatted entries stay text in the form. Use the typed values of the edit for those numbers. Verify with SDK, HTTP, MCP and the grid.

## Rejected batches

A batch with a refused checked paste changes nothing. Compare the complete exported workbook, every calculated result, the rules, the undo and redo history and the revision before and after refusal. Include earlier writes to values, formulas, rules and structure in the same batch, a rule added by the batch itself and dependent results on another sheet. The refusal names only failing cells of the paste. A later valid batch and its undo must be unaffected. Other people must receive nothing from the refused batch, and a retry of the same change must not commit it.

## Results

These checks passed for the revision in the evidence receipts.

- Checked pastes judge formulas and dropdown sources against the proposed values. Refusals name only failing cells and restore the exported workbook, results, rules, history and revision.
- Rules can be listed and inspected for one cell with bounds, choices, prompts, severity and current state. Viewers and commenters are refused. A read-only editor connection can inspect.
- Text, number, logical and mixed checkbox pairs survive toggles, undo, copies and reopening in the engine. The rule form and grid were checked in Chromium with a number pair.
- The installed SDK, HTTP and MCP returned the same results for 25 operations each. These include discovery, refusal, retry, undo, roles, another organisation, an exact stale revision and protection.

A checked paste that contains formulas is still refused where a stop rule applies. Native Excel behavior for dropdowns, warnings and checkbox lists has not been checked. The hosted and native qualifications remain open, so these rows stay partial.
