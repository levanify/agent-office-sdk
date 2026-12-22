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
