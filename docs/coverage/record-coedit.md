# Record collaboration

## RT-41 and CMD-RECORDS-ADD-RECORD, CMD-RECORDS-SET-FIELD, CMD-RECORDS-DELETE-RECORD

Two authors may open the same record. Preserve unsaved inputs when the other editor changes a different field. Show the latest saved value for each untouched field in the open form. On save, validate the merged row and send only local differences. A field's starting value is the value visible when the user first changes that field. If both authors supply the same value, avoid a duplicate write. If both change a field to different values, keep the pending text visible, prevent submission and name the field in the warning. Reload the conflicting fields on request without discarding independent work.

Deletion applies to the whole row. If the record changes after the confirmation appears, require a fresh confirmation. If removed remotely, the open form cannot write or recreate it. A viewer follows live updates with no edit controls.

Verify using a live browser with an independent writer. Compare authenticated installed SDK, HTTP and MCP calls for record discovery, add, set, delete, validation, unauthorized access, retry, undo and restoration. Start concurrent requests from the same revision. Without exactRevision, independent field edits should converge. A competing write to one field or delete against a changed row must return the conflict response and leave the winner intact. Keep exactRevision strict. Reopen the result of a records download independently and compare row identities and values.

## Focused verification

On acf028fd the browser expected an enabled Save contact button and found it disabled. Comparing the full row made an unrelated update block saving the pending email address. At 7119188b the form compares each pending field against its own starting point and the latest value. It merges independently edited fields, keeps a conflicting draft visible until reload and requires renewed confirmation when the row to delete changes.

The clean focused run passed 18 tests across nine files and 371 assertions. The [collaboration report](evidence/rt-41-7119188b-integration.json) has 34 matches per client. Its action-specific subsets cover [creation](evidence/cmd-records-add-record-7119188b-integration.json), [field updates](evidence/cmd-records-set-field-7119188b-integration.json) and [deletion](evidence/cmd-records-delete-record-7119188b-integration.json). The tests use independent authenticated clients with overlapping base revisions. The browser follows live changes from another author and checks a viewer session. Strict browser and server types, lint and formatting passed. No new schema or capability announcements were made. Combined verification, performance, native and release gates remain open.
