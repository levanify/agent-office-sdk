# Record collaboration

## RT-41 and CMD-RECORDS-ADD-RECORD, CMD-RECORDS-SET-FIELD, CMD-RECORDS-DELETE-RECORD

Two authors may open the same record. Preserve unsaved inputs when the other editor changes a different field. Show the latest saved value for each untouched field in the open form. On save, validate the merged row and send only local differences. A field's starting value is the value visible when the user first changes that field. If both authors supply the same value, avoid a duplicate write. If both change a field to different values, keep the pending text visible, prevent submission and name the field in the warning. Reload the conflicting fields on request without discarding independent work.

Deletion applies to the whole row. If the record changes after the confirmation appears, require a fresh confirmation. If removed remotely, the open form cannot write or recreate it. A viewer follows live updates with no edit controls.

Verify using a live browser with an independent writer. Compare authenticated installed SDK, HTTP and MCP calls for record discovery, add, set, delete, validation, unauthorized access, retry, undo and restoration. Start concurrent requests from the same revision. Without exactRevision, independent field edits should converge. A competing write to one field or delete against a changed row must return the conflict response and leave the winner intact. Keep exactRevision strict. Reopen the result of a records download independently and compare row identities and values.
