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

## Focused evidence

The SDK and reader omitted verified metadata while FETCH accepted a
malformed registration at 14325921. The panel at d1f8830d calculated
21.75 but omitted ROUND. An earlier setup tried to use a missing name
before registration and was correctly refused. The retained browser
test waits for the registered name before writing its call.

At 585d3f33 all 23 focused SDK, reader, schema and workbook regression
cases passed. The isolated browser and existing service cases passed
49 assertions together. A viewer, HTTP and MCP saw the same result
and typed metadata. Each outline in that synthetic one-function case
fit within 4 KiB. The saved copy recalculated to 29 after changing
the quantity. Removing the version gave #NAME? and undo restored it.
A read-only SDK parameter tuple now type checks without changing the
setName input schema at d560a2e5. Engine, browser and server type
checks and targeted lint and format checks passed.

This recognizes the canonical typed registration wrapper. Rewritten
third-party expressions and centralized provider management remain
outside this verification. Native Excel results, performance, combined
FETCH contract replay and release qualification are still open.
