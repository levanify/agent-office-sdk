# W01 and C01 · Named style input and refusal

The published document `setNamedStyle` input accepts strings of 1–200 characters for `name`, `newName`, `basedOn` and `next`. Only `name` is required. Only `basedOn` and `next` also take `null`, which clears the link. Compare the input with the protected 2026-12-19 contract and preserve the paragraph default, field descriptions and all other constraints.

A structurally valid request can still fail to resolve. Style lookup and the stored Word name both trim whitespace. Resolve each supplied name before looking up a style or preparing changes. Reject each whitespace-only value as `invalid` with the offending field and the reason `A style name cannot be blank`. Preserve field order and identify all four if several are blank. Keep valid names with surrounding spaces and permit explicit clearing of the two optional links.

The failed edit and any preceding changes in its batch must leave the saved document, revision and undo and redo history intact. Exercise both creation and rename, including whitespace outside ASCII. Save and reopen a valid styled document and inspect its exported Word styles.

## Compatibility boundary

The protected shape and the parent of `c44b9e5b` have no pattern on these fields. The retained CMD-DOCUMENT-SET-NAMED-STYLE and DO-11 cases show that blank creation and rename used to commit a revision. Those successful writes left an empty name after trimming. Keep that behavioral correction visible for review. Restoring the structural contract must never restore those writes.

The shape describes the request before resolution. A schema-only check cannot establish that a name is usable. A blank-name refusal must stand on its own without the server's extra hint for malformed input. Do not change the published reference, compatibility comparison, recorded history or other validation rules.
