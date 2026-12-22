# Record detail layouts

## RT-39 and RT-39-EXT

A private view determines the displayed fields and order when opening an existing row. By default, follow the view's column order. Allow a user to configure one to 64 named sections and assign each visible field once in the intended order. Allow fields absent from the grid and hide fields omitted from the sections. Keep the grid unchanged. Let the user reset to the grid order or switch to another private view. Retain the versioned layout for that file, table and person in the current tab without storing record values. Reopening a direct record address uses the active layout. New records still show all fields. Applying an edit must retain values omitted from the detail layout.

For an object read at a table and record address, accept recordGrid with columns and frozen. Its optional detail contains version 1 and sections with a label and ordered fields. Return those sections in record.detail when specified. Return only the selected fields in record.cells and the matching text. Keep unprojected object reads and table grid reads unchanged. A grid without custom sections projects its ordered columns. This presentation setting does not change the record or grant rights.

Refuse duplicate or blank labels, empty or overlapping sections, unknown fields, unsupported versions, mixed record and collection requests, and detail layouts addressed to a table or individual field. Preserve existing file authorization and host discovery. Compare projection, direct record access, edit, undo, retry, refusal and reopen over the installed SDK, HTTP and MCP. Verify browser editing, layout isolation, restoration, fallback to grid order and viewer restrictions against a real records file.
