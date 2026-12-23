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

### Writer verification

At aa500c106 all four export tests failed because exportXlsb did
not exist. The first diagnostic with the writer passed 35 of 36
tests. One fixture passed the internal mode field instead of the
public inExcel option. Also, Excel manual calculation does not
make the SDK stale. At 326b41276 the corrected fixture observes
a pivot go from current to stale after editing its source. Both
isolated revisions failed the same four missing method assertions.
Their eight records stay in the evidence folder but no longer count,
because the test changed after them. At 0f9a1e3c6 all 36 cases and 11 related
workbook SDK checks passed. Targeted lint, format, engine and
server types passed.

In-memory export of the ten readable references kept 468 of 468
typed values in the independent BIFF12 record reader and after
SDK reopening. All 280 live formulas matched again after forcing
recalculation. The three frozen formulas above remain values only.
Input hashes stayed unchanged. Three synthetic outputs were also
read by an isolated python-calamine 0.6.1 macOS arm64 wheel with
the MIT license and PyPI SHA256
`66373ae273ef356a55b53c2348335274b6d25c08d75a399a3f167d93e13aa1b6`.
This reader received only generated outputs. An initial setup
included a leading apostrophe in the literal value. Using the public
typed text input yielded the requested literal equals sign. The
unchanged comparison then matched both dates, Unicode text, literal
text, booleans, sheet order and totals across the three copies.

| Synthetic copy | Bytes | SHA256 |
| --- | --- | --- |
| Full | 2167 | `16c984ddd7c7c9c50ba8a987dc938fac58d3c0639bf633489d4fd6d51b7769ba` |
| Numbers | 2042 | `092e3f061d9e3d4aed3edc3ca0c77c89b90dcceba9bf6fffbbcaf583ee73a664` |
| Selected sheet | 1686 | `91b3383431a3e01071d89fd1118b3f6b9d85a4d20ce65dc86b69975c390f791e` |

The reader comparison checks caches. Excel opening without repair,
editing, recalculation, saving and style fidelity remain unverified.
Unsupported formulas lose their tokens with a warning. Conversion
preserves number formats and omits other style components, objects,
defined names, unsupported layouts and scripts.

### Provider, client and editor verification

At b26ebed2f the deployment list lacked XLSB and a text provider
could advertise the extension. At 6a440049e the live MCP tool
schema lacked the xlsb format. With 15f72d15b all 6 provider
checks, 8 browser cases and 23 served and installed client tests
passed. These included previous XLS, ODS and menu inventory tests.
The isolated database run reported successful cleanup. Targeted
formatting, lint, browser, server and engine type checks passed.

XLSB follows XLS on the spreadsheet import list and download
menu. A viewer can request a current copy. The installed client
test denied historical access to a viewer, allowed the owner to
repeat a creation without creating duplicates, denied a foreign
tenant and refused stale outputs even in numbers mode. The live
HTTP, MCP and browser test verified selection, a mismatched
extension refusal, original bytes, repeat downloads and editable
formulas after upload. The SDK inspection module used in these
tests is packages/checks/src/engines/binary-results.ts at SHA256
`1b1c5dd76a71185fb2065dcd821552c5efa685bf00dc95b628f65ab6b89f822b`.

SH-78 remains partial. Excel qualification and full fidelity
for styles, layouts, objects, unsupported formulas and defined
names are open. The full integration, release and performance
gates are separate from these focused checks.

## SH-78 · workbook names and dependencies

Carry ordinary visible, unique workbook names for absolute cells
and ranges through XLSB. Include numeric, Boolean and text constants
on whole-file copies. Preserve definition indices, tab binding,
absolute positions on the wide grid and case-insensitive lookup.
After import, editing a dependency must update dependent formulas,
including SUM. Undo and a subsequent XLSX conversion must preserve
the name references.

Keep unsupported, ambiguous, hidden, local, relative, external,
empty and executable definitions out of the editable name map.
Prevent an omitted entry from changing another entry's index.
Disclose omitted definitions and frozen formulas. Numbers-only
copies must contain no definitions. Keep only absolute references
within the selected sheet on a single-sheet export. Refuse malformed
record lengths. Validate with synthetic records, workbook edits
and independent scans of the resulting workbook and sheet streams.

Of the three frozen results in the retained sample, the internal
name operand in testVarious.xlsb points to a hidden definition
with no formula. bug66682.xlsb uses an external reference and an
array invoking a function outside the workbook. None is evidence
for making hidden or externally bound operands live.

### Name verification

49d705200 exposed four failures. Omitted names stopped a dependent
SUM from updating, an invalid name length was accepted, and both
whole-workbook and selected-sheet exports lost their declarations.
All four passed with a16409567, along with 32 XLS and XLSB regression
cases. Engine and server types, focused lint and formatting passed.
The independent record and SDK comparisons across the 10 readable
XLSB and 13 XLS files matched 2,234 saved values. The same six XLS
differences remained among 1,535 live results. Three XLSB and 511
XLS formulas still rely on caches. Formula-based names, local names,
relative references, signed expressions and hidden names remain
outside the supported name subset.

## SH-78 · cell formatting

The retained files have 27 cell style records. Five point at a
non-default font. One uses vertical centering. Number formats alone
lose those differences. Read and write ordinary BIFF12 cell style
records keyed by font, fill, border, alignment and number code.
Keep point sizes in twentieths, weight, emphasis, text rise,
underline style, fixed RGB and indexed or theme colors, pattern
fills, directional borders and text rotation including stacked
text. Preserve different appearances with the same number format.
Handle missing style tables with a default only for index zero.
Refuse invalid style links and truncated records. Warn when a
gradient must be reduced to a solid fill. Workbook theme palettes,
conditional formats, rich text runs and gradients remain outside
this individual cell format comparison.

Compare synthetic binary fields and independently encoded style
fixtures with styles in the resulting XLSX. Check edit, undo,
reopen and the retained formula comparisons. Keep external Office
qualification separate.

### Cell format verification

The four cases failed at 1dd24fed8. The imported face was Calibri
instead of Aptos, an incomplete cell style passed, RGB bytes were
absent and gradient reduction had no warning. At 814a8e3bd all 34
focused binary and authoring checks passed with lint, formatting
and strict engine and server types. A separate record reader matched
the font name digest, weight, size, italic and strike flags, rise,
underline, color kind and index or RGB, scheme, ordinary alignment
bits, indent and angle for all 468 nonblank cells in stream order
across ten files. Of these, 291 used a nonzero input style index.
Only synthetic cases exercise non-default fills and borders.
No reference input changed.

All 468 values and 280 live calculations still matched. The same
independent synthetic Calamine comparison passed again. The
additional style records change the output digests.

| Synthetic copy | Bytes | SHA256 |
| --- | --- | --- |
| Full | 2190 | `b2712c438021688bad6d8ccf936d7787888f6927fb927a44ee72e5205dd36305` |
| Numbers | 2065 | `3e8d4d31301482e01ed2f1030862299ae84b3c9bc38d01fc67ad4dfcb3080f15` |
| Selected sheet | 1704 | `0a479ee14d474ea3453ca12c414a30a647da037579000649846d8e2773bba198` |

Visual parity remains unverified. Theme palette
translation, conditional formatting, rich text and gradients still
need independent support and native confirmation.

## Binary function operands for SH-74, SH-75 and SH-78

When opening and saving ordinary cell formulas in XLS or XLSB, retain
the following functions as editable calculations. Preserve their saved
answers on import and recompute after a dependency changes or the caller
explicitly recalculates. Keep the calculations live after saving a modern
workbook. Leave unrecognized or external functions on the existing
disclosed cached-value path.

| Function form | Selectors |
| --- | --- |
| Fixed, one argument | ISREF 105, SINH 229, COSH 230, TANH 231, ASINH 232, ACOSH 233, ATANH 234, ERROR.TYPE 261 |
| Fixed, two arguments | SUMXMY2 303, SUMX2MY2 304, SUMX2PY2 305, INTERCEPT 311, SLOPE 315, PERCENTILE 328 |
| Fixed, three arguments | POISSON 300 |
| Argument count in the call | IPMT 167, PPMT 168, RANK 216, DAYS360 220, DEVSQ 318, AVERAGEA 361, MAXA 362, MINA 363 |

Encode range and cell operands of the three paired sums and two regression
functions as arrays. ISREF, DEVSQ, AVERAGEA, MAXA, MINA, the first argument
of PERCENTILE and the second argument of RANK take references. Other direct
references in these functions supply values. Verify token classes and
selectors independently of the importer's interpretation.

The retained FormulaEvalTestData.xls section labels and binary calls
establish these selectors. For 361 the corresponding three formulas in
FormulaEvalTestData_Copy.xlsx identify AVERAGEA. Other rows in the two
files can be shifted, so a matching address alone cannot establish a
mapping. Native compatibility and exact recalculation equivalence remain
separate checks.

### Function comparison

The initial synthetic setup selected a single cell for a grid write.
The SDK refused that write before testing conversion. With full ranges,
179ed5f7c demonstrated zero editable functions out of 23 on both routes
and two missing binary token sequences. At 87940550c, 44 cases passed
across 13 suites, including four new cases. Engine and server types,
focused lint and format passed. The three claim histories and 53
source and test hashes passed.

All 13 XLS and 11 XLSB digests were identical before and after the run.
The encrypted XLSB remains refused. The 23 readable files matched
2,234 of 2,234 typed source values on opening and XLSX conversion.
The 22 eligible binary copies matched the same values. The hidden
worksheet in TwoSheetsOneHidden.xls still prevents XLS writing.

| Source | Live before | Live now | Exact on forced calculation | Cached formulas only |
| --- | --- | --- | --- | --- |
| XLS | 1,255 | 1,402 | 1,386 | 364 |
| XLSB | 280 | 280 | 280 | 3 |

The six earlier differences in xls-exchange.md remain. Of the 147
newly active XLS formulas, 137 match exactly. In FormulaEvalTestData.xls
eight paired sums with no numeric pairs save #DIV/0! and calculate a
number. One DEVSQ range without numbers saves #NUM! and calculates
#DIV/0!. The unsupported calculation generation remains unchanged.
One INTERCEPT differs by 4.440892098500626e-16. These results occurred
on both conversion routes. Keep all sixteen differences open for
independent verification. The existing numerical thresholds, reference
files and native holds are unchanged.

## SH-74, SH-75 and SH-78 · scalar area intersection

Ordinary binary cell formulas can supply an entire area as a single
value. In FormulaEvalTestData.xls, 176 cached expressions begin with
a value-class area. Among them, 41 align with a vertical range, 59
with a horizontal range, one denotes a single cell and 75 do not
intersect uniquely. The saved answers include 67 #VALUE! results
from the last group. Other expressions can consume the error.

Use the workbook's ordinary scalar calculation mode for these
operands even if newly typing the same expression would spill.
Choose the value in the formula's row for a column or in its column
for a row. Read a single cell regardless of alignment. A scalar
numeric function receiving a nonintersecting or two-dimensional area
returns #VALUE!. Preserve the initial cache, update through edits
and undo, and repeat after XLSX and binary reopening.

If a would-be spill has a reference-class or array-class area,
keep the existing disclosed cache fallback. Never enable an array
formula or unknown token by discarding its operand class. Retain
ordinary aggregations and paired array calculations.

### Scalar area comparison

At a396b3413, edits and recalculation left four stale results across
XLS and XLSB. The reference and array controls stayed cached. At
1381b4ac8 all 49 tests across 14 suites passed, including these
controls, an XLSX conversion and a second binary copy. Engine and
server type checks, lint, formatting and proof history passed. The
three rows cover 54 distinct source and test files.

The 24 retained hashes are unchanged. The 23 readable workbooks still
matched all 2,234 initial values on import and both eligible export
routes. On forced calculation, 1,844 of 1,862 live answers matched.
Of 180 newly live answers, 178 match. XLS now has 1,582 live and
184 cache-only answers. XLSB retains 280 live and 3 cache-only
formulas. This is separate from native qualification.

The 16 prior differences remain. One additional TAN differs by
1.2363443602225743e-12 and one DOLLAR call reads a pound-denominated
text input but returns #VALUE! instead of a formatted amount. Keep
the original results and investigate regional input handling.

## SH-74 and SH-78 · arithmetic in workbook constants

Import visible, unambiguous workbook constants from XLS and XLSB.
Retain them on a full XLSB copy and after conversion to XLSX. Support
numeric, logical and text literals including mixed-width BIFF8 strings
and escaped quotes. Support signs, grouping, percentages, arithmetic,
comparison and concatenation of these literals. Retain raw operators,
not just current results. Verify edits by name, case-insensitive lookup,
undo and the effect on dependent cells.

Exclude constants from single-sheet and numbers-only binary copies.
Hidden, function-based, externally bound, ambiguous and local names
remain excluded. Omission must never shift another name's index. In
the retained FormulaEvalTestData.xls all twelve unresolved indexed
uses point to a hidden name. Keep those results cached.

SH-75 remains on the established default writer contract. The separate
review revision 628eef11e preserves the experiment, the failure of an
existing cache expectation in legacy-criteria.test.ts and both outcomes.
The source names are unambiguous. A change to that contract requires
owner review. There is no separate live-constants option for XLS export.

### Named expression verification

At fe963a539 the imported XLS kept a stale 8.75 instead of computing
−0.5 from indexed declarations. In XLSB a name edit left dependent
calculations unchanged and an independent stream scan found no
arithmetic declaration. Both omission controls passed. At 95de14bbf
all 57 cases passed, including the prior mixed-field XLS writer case.
Engine and server types, lint, formatting, three proof histories
and 60 linked file digests passed.

An isolated Calamine 0.6.1 read matched all four synthetic saved
answers on each file, including mixed-script text. That reader
checked stored values. The SDK tests separately changed and undid
names after reopening XLSB and XLSX.

| Synthetic output | Bytes | SHA256 |
| --- | --- | --- |
| Default XLS | 5,632 | `2fa38ecd3cca8a543998d1a34296b78370853c9c6594466d8eca639790ee7bb7` |
| Full XLSB | 1,872 | `5c1a31bd847723bbb487b79eee898deb8e3a02d5336797e610e4efe158df5e90` |

The 24 retained digests stayed unchanged. The 23 readable sources
and 22 eligible binary copies preserved all 2,234 compared values.
Forced recalculation matched 1,846 of 1,862 live results. The 16
differences, 187 cached-only formulas and native checks remain open.
XLS export still freezes named constants under its existing policy.

## SH-78 · worksheet dimensions

The twenty retained BIFF12 worksheets declare default heights of
246, 288, 300 or 312 twentieths of a point. One declares a default
column width of 2,764 units. Six column intervals carry explicit
widths of 4,729, 4,702, 20,089, 6,080, 2,344 and 5,214 units.
Each unit is 1/256 of the file's character width. Preserve these
sizes in XLSX and XLSB, including nondefault physical row heights.
Keep the existing fallback where the default width is unspecified.

Preserve explicit sizes on cells and sparse, otherwise empty rows
and columns. Serialize row records in position order, coalesce equal
adjacent widths and round once to the closest binary unit. Test
editing, undo, conversion through XLSX, selected-sheet and numbers
copies. Refuse malformed or oversized geometry. Existing hidden
row and column export refusals still apply. Outline behavior and
line-level style overrides are separate from these dimensions.

A default row height other than the usual 300 twentieths is a chosen
size in the written worksheet. Mark it as set by hand, otherwise a
reader may measure the default font again and return to 15 points.
Resized rows without cells do not extend the declared used range,
which describes stored cells only. A hidden row that also carries a
height still blocks export.

### Dimension comparison

At 96d3b388d three of four cases failed: a 15.6 point default became
15, an oversized row was accepted and chosen widths were dropped. The
hidden column refusal already held. At bee64f757 two further cases
failed: a changed default height was not marked as chosen and a resized
empty row stretched the used range. At d8048c7cc all 70 cases in 16
binary and legacy suites pass, including the cached constant contract
for XLS. Engine and server types, lint and format pass.

Ten readable retained XLSB workbooks were imported, exported and
compared record by record. All 20 worksheets kept their default height
and default width, all six column widths returned with their original
units and no row lost a height that differed from its default. Rows without
cells or a chosen size are not written. All 2,234 compared values
still match, and 1,846 of 1,862 forced recalculations, as before.
The encrypted workbook stays refused. Native Excel
opening remains open.

## SH-78 · groups, measured heights and legacy dimensions

Rows and columns can be grouped up to seven levels deep. XLS and XLSB
copies write the level of every row and column, the mark on a folded
summary line, the deepest level of the sheet and whether the summary
sits above or left of its details. Reading either format restores the
same groups. A folded group from a file can be opened again, which
shows its rows or columns. A row or column with a level and no chosen
size keeps the default size of its sheet. Copies that would hide rows
or columns are still refused, so a folded group must be opened first.

Excel stores a height for each row, also when that height was measured
from the cell text and nobody chose it. Keep the two apart. A measured
height keeps its value in XLSX, XLSB and XLS copies and stays unmarked,
so that Excel continues to fit the row to its text. A height chosen by
hand is marked as chosen. Setting a height by hand marks a measured row
as chosen, and undo returns the measured height without a mark.

XLS copies carry the default row height and column width, chosen row
heights and column widths, and groups. Heights are twentieths of a
point and widths are 1/256 of a character, as in XLSB. An XLS sheet
ends at row 65,536 and column 256. Sizes after that edge are left out
and named in the notes. Heights over 409.5 points and widths over 255
characters are refused on export. One retained XLS file stores a row
653.25 points high, above the highest size that Excel allows. Open such a
file with the row at 409.5 points and say so. Refuse a default height
over the limit and other malformed records. The default width in an XLS
file may be given in whole characters or in exact units. The exact
units win when both are present.

### Group and size comparison

At 5d41c677a all four XLSB cases failed as assertions: levels and
summary marks were dropped and a measured height was marked as chosen.
At e61616d24 all seven XLS cases failed: no sizes or levels were read
or written. The same eleven cases pass with the product commit.

321 distinct XLS files from the retained reference projects opened,
left as XLS and opened again. In their 736 worksheets the default sizes,
16,105 sized or grouped rows and 21,845 such columns came back equal,
with their levels, folds and measured marks.
The default width was compared to 1/64 of a character. 17 more files
hold hidden or protected data and still refuse an XLS copy. The other
files were refused on opening for reasons that existed before, such as
encryption, chart sheets or embedded parts. The ten XLSB files kept
every default size, width and height, and the one measured height that
was marked as chosen before now stays unmarked.

Open: Excel and LibreOffice opening, row and column styles, sizes in
hidden groups on export, and fitting measured rows again after an edit
in the editor.
