# W01 and C01 · Named style input and refusal

The published document `setNamedStyle` input accepts strings of 1–200 characters for `name`, `newName`, `basedOn` and `next`. Only `name` is required. Only `basedOn` and `next` also take `null`, which clears the link. Compare the input with the protected 2026-12-19 contract and preserve the paragraph default, field descriptions and all other constraints.

A structurally valid request can still fail to resolve. Style lookup and the stored Word name both trim whitespace. Resolve each supplied name before looking up a style or preparing changes. Reject each whitespace-only value as `invalid` with the offending field and the reason `A style name cannot be blank`. Preserve field order and identify all four if several are blank. Keep valid names with surrounding spaces and permit explicit clearing of the two optional links.

The failed edit and any preceding changes in its batch must leave the saved document, revision and undo and redo history intact. Exercise both creation and rename, including whitespace outside ASCII. Save and reopen a valid styled document and inspect its exported Word styles.

## Compatibility boundary

The protected shape and the parent of `c44b9e5b` have no pattern on these fields. The retained CMD-DOCUMENT-SET-NAMED-STYLE and DO-11 cases show that blank creation and rename used to commit a revision. Those successful writes left an empty name after trimming. Keep that behavioral correction visible for review. Restoring the structural contract must never restore those writes.

The shape describes the request before resolution. A schema-only check cannot establish that a name is usable. A blank-name refusal must stand on its own without the server's extra hint for malformed input. Do not change the published reference, compatibility comparison, recorded history or other validation rules.

## Verification

At `420ef7f7` a whole-schema equality check also detected previously reviewed additions to text and paragraph formatting. The focused comparison at `7589d5ab` uses the repository's compatibility rules across the full input and checks the name schemas, required fields and default kind exactly. It reported four breaks. The two refusal and Word persistence controls passed before the repair.

Commit `970879dc` restored the input shape and moved the blank-name check to the first step of resolution. A schema-only client can now submit a whitespace-only name. The edit still refuses it and returns each offending field. A server response can omit the schema-derived pattern hint. No machine-readable refusal code changed.

The following suites passed under Bun 1.5.0 with 98 tests and 247 assertions across six files.

```bash
bun run test packages/checks/src/contracts/named-style.test.ts \
  packages/doc/src/read/command-guards.test.ts \
  packages/doc/src/read/heading-inheritance.test.ts \
  packages/checks/src/documents/every-edit.test.ts \
  packages/checks/src/documents/what-a-change-rests-on.test.ts \
  packages/doc/src/editor/raw-edits.test.ts
```

Focused lint, formatting and strict engine and server types passed. The saved Word package was inspected directly, without a native Word trial. `bun run contract` still exited 1. Compared with `15523ebf`, exactly the four named-style input diagnostics disappeared. The remaining 59 history failures and 299 items for review were unchanged.

## Registration review

The registered input at `7589d5ab` had SHA-256 `f3aa8f9a40a507aac2a8b8c15bf1ab99cee53826009a4c46389733042ad96150`. Removing only the four `\S` pattern properties below from those serialized schema bytes produced the exact input emitted at `970879dc`, SHA-256 `cdcb568fcc77456e4dbed0ed2e46e55c400983127236de9c59e1871f09e73f47`.

- `properties.name.pattern`
- `properties.basedOn.anyOf[0].pattern`
- `properties.next.anyOf[0].pattern`
- `properties.newName.pattern`

The earlier published input, command registry and reference snapshots are unchanged on this branch. The separate expanded audit therefore stops at `CMD-DOCUMENT-SET-NAMED-STYLE changed contract`. The DO-11 and CMD-DOCUMENT-SET-NAMED-STYLE proof histories, retained failures, fixture links and file digests passed focused verification. Both claims remain partial pending the registration review, integrated checks and remaining evidence.
