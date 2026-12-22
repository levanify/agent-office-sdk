# Contact editor

## RT-01 and CMD-RECORDS-CREATE-TABLE

A host may enable contact tables separately from Boards with the contactTables option of OfficeWorkspace. In the app, show the new contact file choice only when the server advertises records.createTable. Preserve the normal Office and Board choices. Discover editing controls through the file's allowed operations and the current role. The editor is also usable from an independently embedded workspace.

An editor can create an empty file, name a table, customize ordered fields, choose required values and save a schema. Provide email, phone, URL and text fields. Each has a stable identity independent of its label. Validate a whole record before applying edits. Keep international punctuation and exact display strings. Distinguish an omitted optional value from text. Show normalized contact values without treating arbitrary text as a link. Explain invalid inputs and keep pending changes available to correct. Protect a stale draft when another author changes the same record. Support adding, editing and deleting, undo and redo, inspecting the original file and downloading and reopening .records bases.

Use the real browser, production server with test-local edit announcements, authorized agent actions and a shared workspace. Compare what the editor saved with the agent's object reads. An agent edit appears in an open editor and persists through reload. A viewer may inspect but cannot mutate, and an unannounced operation has no control. The existing typed SDK, HTTP and MCP comparisons and native and performance holds remain in force.

## Browser evidence

The isolated opening case at f8a13231 found zero editors for an agent-created file where it required one. The embedded host and editing cases at 11e6319f exposed two further issues during implementation. The initial editor labeled its header and its container alike. A shared mutable row map also left the editor showing the old table after the server accepted a new one. The editor at a21909c8 names the container once and reads a new table and row snapshot on each live revision.

The opening and embedding cases passed after the labeling fix. The editing case passed all 18 assertions after the snapshot fix, including concurrent agent edits, invalid values, undo and redo, download, import and viewer access. Changed sources passed the repository rules, Bun lint, Oxlint and browser types. These are focused checks. Rebind shared host sources and repeat the installed client comparisons on the combined revision. The existing Office, performance and release holds remain open.
