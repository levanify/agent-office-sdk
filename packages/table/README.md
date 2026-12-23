# @office/table

**Contact tables are in preview.** Preview means you can use it now, but it may change without our compatibility promise. Do not keep important files in it yet.

Known limits: in the workspace contact tables have no comments panel, and they open and download only as a `.records` file.

Use `tables.create(title, host)` for a new relational table and `tables.open(bytes, host)` for saved data. Handle refusals before using the session. Check the access decision for each operation before returning rows to another user or agent.

The public module includes XLSX import, recurring records, workflows and table history.
