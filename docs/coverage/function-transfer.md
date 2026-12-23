# SH-44 · Importing workbook functions

Use the existing workbook import and setName edit. A file outline can
carry a complete, portable namedFunction alongside an ordinary name.
Report the original name, parameter names in order, optional local sheet
and formula parts. Keep literals separate from sheet and address pairs.
Only transfer a visible, standalone LAMBDA with direct, mappable single
sheet references. A function may call itself. Reject implicit dependencies
on other names, hidden sources, workbook links, tables, three-dimensional
references or dynamic lookup. Suppress the body and reference fragments
for restricted functions in the outline, including the text preview.
Do not exchange typed registrations through this path.

In Names, search accessible spreadsheets and load a page of functions.
Select a definition, map its source sheets to existing local sheets,
preview the destination formula and apply it through setName. Refuse a
missing map. A matching name in the same scope requires explicit replace
consent. Refuse a concurrent collision and retain the destination state.
A source read never writes to either file. Treat imported definitions
as independent copies, with no refresh or background access.

Check the SDK, typed outline and authority boundaries. Verify conditional
access, missing mappings, literals matching addresses, hidden dependencies,
case-insensitive collisions, wrong arity, recalculation, undo, redo, a
retried update and reopening an XLSX. Keep the existing import tests and
native release requirements.

## Focused checks

At 01728a99 four failures covered absent function parts, a restricted
name printed in the preview, invalid response metadata accepted, and a
target definition silently capturing a source dependency. The editor
also lacked Import function at 27bedea3. The latter is recorded only as
a passing regression because cd981052 corrected how the test locates
the two named dropdowns after opening the panel.

At 881bd393 all four failures passed, plus seven existing name and
calculation cases and the isolated browser with PostgreSQL (24 assertions).
The four-role fixture covered a hidden name, another function, indirect
lookup, a very hidden sheet, a literal address and a self-recursive call.
The editor imported through the same outline and setName as HTTP and MCP.
Format, lint, engine, browser and server types passed. Ten local proof
records checked against 147 files. SH-65, BO-01 and DO-16 remain central
schema rechecks. Native and release qualification are still open.

The UI copies the inspected revision. It does not recursively copy name
dependencies, other workbooks, registrations or source data. These
workbook-specific functions remain outside this transfer format.
