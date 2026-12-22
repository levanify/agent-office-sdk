# BO-07 and BO-07-EXT · Reusable Board templates

Apply [independent duplication](../coordination/units/boards/BO-07.md) and the [library extension](../coordination/units/boards/BO-07-EXT.md) to each authorized host. Reopening the same file preserves identity. Copying makes fresh frame and connector IDs and remaps every parent and endpoint. Retain the geometry, paint order, locks, visibility, styles and local content. Keep comments, private session data and external source pointers out, including live record, sheet and calendar bindings. Reject malformed source bytes or duplicate identities before producing a copy.

## Collaboration

On hosts that support Boards, create accepts an optional boardTemplate object containing up to 32 trimmed tags of 1 to 64 characters. Require a Board artifact as the source. Reject uploads, blank creations, other artifact kinds, asNew and cameFrom when this option is present. Empty tag lists are valid. The action is still create. Preserve ordinary file rights, approval and retry checks. Require a source read and destination editor permissions. The private result is a new independent file. Publishing the same request twice returns the same ID, reusing a change ID for incompatible input is refused. No original rights travel with a copy.

Use each template file's persistent artifact ID as its lookup key. Keep its tags and immutable template status in validated Board metadata. Give its owner the ordinary file-sharing controls. Enforce read-only content on every Board operation, including direct requests. Keep the original editable. Search the user's accessible Boards by template tags and titles. Inspect the outline to verify metadata. A matching title or label alone never makes something a template. Instantiate through create with from and a new title. Leave the saved template alone and omit template metadata on the new editable copy. An authorized template reader can instantiate into a location they may edit. Removing access denies fresh use.

## Local library

Validate each detached publication before retaining it. Keep retries idempotent by key, reject incompatible reuse and isolate search results from caller mutation. Every clone gets independent IDs. Match names and tags case-insensitively. Verify the editor, installed action client, HTTP and MCP on isolated fixtures and check saved artifacts after restart. No native Office or performance claim accompanies these checks.
