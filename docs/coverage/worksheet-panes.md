# SH-05 · Frozen headers and hidden lines

Keep the number of frozen rows and columns separate from the identity of hidden lines. When inserting or deleting before a frozen header, preserve the header boundary and update both split counts. When a line in the scrolling pane is hidden, open at the first visible row or column beyond the split. Showing the hidden lines again must restore the default origin after a save and reopen. Respect a workbook's intentional scroll position when that position is still visible.

Check the physical sheet XML, insertion and removal, saved identities, undo and redo, file access and refusal. In the browser scroll away, hit a frozen cell and a scrolling cell, reload and verify the fixed boundaries. Use the same registered commands with the installed SDK and both transports. Do not change protection or per-person preferences.

## Results

At `e909cdc0` the [export tests](../../packages/checks/src/engines/worksheet-panes.test.ts) found the correct physical split of three rows and three columns after insertion, but the pane pointed at hidden D4 instead of visible F6. A manually scrolled pane stayed at hidden J20 instead of moving to K21. The exporter had derived a new origin by adding one to the frozen counts and had only rewritten existing views on view changes.

At `d76c3828` the exporter follows the visible axes, considering scroll and split separately. The two cases and the authoring suite passed 17 tests and 155 assertions including undo, redo, XLSX reopen, restoring hidden lines and preserving a deliberate manual scroll until those lines become hidden.

At `19ef6f98` the [editor](../../packages/checks/src/beside-chat/worksheet-panes.test.ts) scrolled to AZ150, selected B2 under both frozen headers, returned to the scroll origin and selected E5 beyond the hidden lines. The same exercise after reload passed, nine assertions in total. The [client suites](../../packages/checks/src/server/worksheet-pane-clients.test.ts) passed 68 assertions including 45 matching observations across the installed SDK, HTTP and MCP. They checked actual exported panes and protected worksheets. Engine, server and browser type checks, lint and format passed.

The protection and Office file feature suites passed another 20 tests with 166 assertions, totaling 40 focused tests with 398 assertions. If no visible rows or columns remain beyond a split, the exporter keeps a valid address without revealing any hidden data. Native Office behavior and combined release gates remain open.
