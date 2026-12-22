# SH-78 · binary workbook exchange

Import an XLSB package through workbooks.importOffice and the existing
spreadsheet creation route. Follow only internal package relationships.
Open workbook.bin and its BIFF12 worksheets in tab order, checking
relationship kind, record boundaries, cell order and conversion limits.
Support ordinary cells, RK, shared and inline Unicode text, errors,
booleans, numeric serials and cached formula results. Read cell number
formats, the 1904 date flag and worksheet visibility. Keep supported
ordinary and shared formulas live, including full-width references,
arithmetic, SUM, IF and text. Verify edits, undo and reopening through
the native snapshot and XLSX. Surface the loss of unsupported formulas,
features, names and styling. Do not execute links or macros. Refuse
encrypted, protected, truncated and structurally unsupported input.

Write XLSB through exportXlsb and the existing download route. Support
whole workbook and named sheet copies, formula and numbers-only modes.
Emit independent binary workbook, style and worksheet parts. Verify
typed caches, date system, custom formats and formulas by inspecting
records independently, reopening and recalculating after edits. Refuse
hidden content, access restrictions, stale results, invalid selections,
refresh-copy requests and conversion limits. Keep loss notes visible.

Register XLSB after XLS for spreadsheet discovery, upload and download.
Check live HTTP, MCP, editor and agent paths, access, stale versions,
wrong file types and repeat downloads. Keep earlier formats available.

## Reference scope

Inspect the following retained Apache POI spreadsheet fixtures locally.
Compare package structures, typed values and formula caches separately
from results after recalculation. Recheck the input hashes after each
comparison. Do not distribute input data. Native Excel opening, editing
and saving remain required for qualification.

| Workbook | SHA256 |
| --- | --- |
| 51519.xlsb | `53ebff181db309ae9b602780591836515678db7590aeb59942f9c3348fe61192` |
| 62815.xlsb | `2c1da74896f383b8cb33cb128bfeef20783572b81ca48410229bb098ac5c3565` |
| Simple.xlsb | `41b0c82bfa682f968d69e05e23137232d6c89ea4f24439786f0b779be319929b` |
| WithTextBox.xlsb | `019fcd1672d45d557fcc4e2de334c8685a49c07c132075a3618c83db832f08b4` |
| bug66682.xlsb | `490f0430a6bd44bdf697c7a41a898bce632ce2b775797c3b8c1517764c0900b3` |
| comments.xlsb | `d22daaebbc2a18d29cc3d6f1bb257cad1d880a32311a7def0b288f795b6340d6` |
| date.xlsb | `fbb969989aabed2e057b2ddfc4cfd10ef1f6ebe9b7697c3755283515158d5b09` |
| hyperlink.xlsb | `6675f4bde45d1291e1d56783b7abe2857f56837ca674c7877dfc125fb49a4724` |
| protected_passtika.xlsb | `316aafa78433238ea38ecd39be718f3b64a81f54f95fa942a1038104ead99c5e` |
| sample.xlsb | `8cf995ace93f9d0e3bf34b6bdb1355ff46db2d418f6f3fb7943fdc4ca1db4d1b` |
| testVarious.xlsb | `8c600e97d719b0266dcfb49c1872feb8d10c6ed12bc768ff16ace7dae555ebfc` |

## SH-78 · alternate tab declaration

The first comparison read 9 packages and matched all 467 typed
cells including 280 live formula results before and after calculation.
Three formulas used caches only. The encrypted file was refused.
Simple.xlsb used a different tab layout and failed before a cell
could be read. All three of its records have an extra zero field
between visibility and the nonzero tab ID. The string lengths and
relationship IDs align at offset 12. Require the complete record
shape and exact relationship binding for either layout. Refuse an
absent tab ID, trailing bytes and duplicate numeric tab IDs.

### Reader verification

All five initial cases failed at b810336b4. Both alternate tab
cases failed at 0e6dd0660. The independent binary fixture is
packages/checks/src/engines/binary-fixture.ts with SHA256
`71ef30dfdc8cce180f8201c6f9e12c8c7e6e26654dd81b0c24c2891db75a216a`.
With e8216c59b the targeted suite passed all 32 cases across
10 files including prior XLS and ODS regression checks. Targeted
lint, format, engine and server type checks passed.

After independently selecting tab layouts by exact record length
and relationship match, the local record reader and SDK agreed on
all 468 typed cells across the 10 unencrypted files above, including
283 formula caches. Reopening as XLSX preserved the same values.
All 280 live formulas matched after forced recalculation. The other
three retained only their caches. Two were an external reference
and an array in bug66682.xlsb, and one used a name in testVarious.xlsb.
The SDK refused protected_passtika.xlsb as locked. All 11 source
digests remained identical. This measures worksheet values only.
It does not qualify objects, styles, links or Excel interoperability.
