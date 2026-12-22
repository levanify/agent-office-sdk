# SH-48 · Inspect a registered workbook function

An authorized workbook reader can inspect a visible registration by name
in the outline. Return its package, version, ordered scalar parameters,
return type, unique permitted calls in first use order and the enforced
limits of eight parameters, 512 expression characters and 128 tokens.
Keep the body private. Only recognize a workbook-scoped definition that
matches the typed wrapper and passes the registration checks. A matching
name alone, a hidden definition, a forged guard or a body with other
dependencies grants no registration metadata. Preserve ordinary names
and portable functions separately.

Use the existing setName signature and the Names panel for registration.
Show limits before saving and parameter types and dependencies afterward.
Compare the same result in the live editor, typed SDK, HTTP and MCP.
Check deployed schema discovery and bounded replies. Exercise an XLSX
copy, input changes, immutable versions, permissions, isolation, conflicting
registrations, retried removal, missing versions, undo and redo. Keep
independent native evaluation and release verification separate.
