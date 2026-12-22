# SH-74 · Import an Excel 97–2003 workbook

Use the existing workbook import and file creation boundaries for
files named with the XLS extension. Convert the Workbook stream of
an OLE compound file into the editable modern workbook model. Keep
the original upload separate from the new XLSX export.

Check stream identity, sector and mini-sector chains, record lengths,
BIFF8 version, offsets, dimensions, sheet identity and protection.
Refuse damaged, encrypted, protected or earlier-format workbooks with
a specific explanation. Never load external sources or run scripts.
Keep worksheet order, visibility, names, date system, numeric formats,
literal cells, errors, booleans, continued text and saved answers.
Bound input bytes, populated cells and expanded characters.

Translate supported formula tokens to live spreadsheet expressions.
Cover anchored references, operators, areas, SUM, IF, text functions,
DGET and unresolved field names in criteria. Show omitted formatting,
objects and other fidelity losses. For unsupported tokens, preserve a
saved literal instead and identify which token was unsupported. Refuse
conversion if that would leave an answer unknown. Limit diagnostic
volume without including user data. Verify recomputation, edit, undo,
redo and another edit after XLSX reopening. Compare retained files
read-only with the independent cached results used by the test suite.
Keep native application and release qualification separate.
