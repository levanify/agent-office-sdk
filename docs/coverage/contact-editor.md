# Contact editor

## RT-01 and CMD-RECORDS-CREATE-TABLE

A host may enable contact tables separately from Boards with the contactTables option of OfficeWorkspace. In the app, show the new contact file choice only when the server advertises records.createTable. Preserve the normal Office and Board choices. Discover editing controls through the file's allowed operations and the current role. The editor is also usable from an independently embedded workspace.

An editor can create an empty file, name a table, customize ordered fields, choose required values and save a schema. Provide email, phone, URL and text fields. Each has a stable identity independent of its label. Validate a whole record before applying edits. Keep international punctuation and exact display strings. Distinguish an omitted optional value from text. Show normalized contact values without treating arbitrary text as a link. Explain invalid inputs and keep pending changes available to correct. Protect a stale draft when another author changes the same record. Support adding, editing and deleting, undo and redo, inspecting the original file and downloading and reopening .records bases.

Use the real browser, production server with test-local edit announcements, authorized agent actions and a shared workspace. Compare what the editor saved with the agent's object reads. An agent edit appears in an open editor and persists through reload. A viewer may inspect but cannot mutate, and an unannounced operation has no control. The existing typed SDK, HTTP and MCP comparisons and native and performance holds remain in force.
