# SH-64 · Cell discussions

## S04, S26, P05, U10 and ACTION-FETCH

A commenter can start a thread on a cell and another commenter can reply to the original ID, resolve and reopen it after an editor inserts rows, moves the cells or changes a tab's name. Preserve each author, body, reply ID, parent ID and open state. Keep separate discussion histories apart, including on sheets with the same coordinates. A closed thread cannot receive a reply until reopened. A note and a threaded comment cannot occupy the same cell.

When reading discussions, omitting the address requests all threads. A named sheet includes threads on otherwise empty cells. A named rectangle includes only intersecting anchors. Never turn an absent sheet, invalid range or ambiguous bare cell into a whole-workbook query. Use the same invalid-address refusal as reading values. Viewer and foreign-tenant refusals must protect all thread content.

Verify on the installed SDK, HTTP, MCP and an actual editor. Discover the commenter commands, retry a reply once, inspect stable identities, change permissions, undo and redo resolution, and compare the saved workbook with XLSX export and import. Measure native Excel interoperability separately under the existing Office gates. Use focused evidence and leave integrated qualification to the coordinated run.

## Focused results

Isolated revision `e7c20cce` received three unrelated comments for an absent tab. It also returned only the populated A1 discussion when a whole-sheet request should include one at blank J50. The reader treated failed address resolution like an omitted filter and compared the whole sheet against its populated bounds. At `71106bff`, the reader refuses an unresolved explicit target and checks sheet identity before limiting a range by intersection.

At `29d61f9a`, five server cases passed with 102 assertions. The 60 installed SDK, HTTP and MCP observations cover discovery and roles, foreign access, revision conflicts, movement from B2 through B3 to D5 on a renamed tab, reply identity and retries, undo, redo, resolution and reopening. A separate XLSX export and reimport retained the thread at C2 after inserting both axes, with both authors, bodies, parent relationship and resolution state. This is an internal round trip. Independent native Excel evidence remains open.

The browser case passed with eight assertions. A commenter followed another user's thread from B2 to B4, navigated there, replied, resolved the discussion and reopened it after reloading. Four existing read, privacy and note boundary suites passed 155 cases with 441 assertions. Engine, browser and server types, lint and formatting passed. Integrated checks, applicable performance and Office gates remain open.
