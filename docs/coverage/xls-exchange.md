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

## SH-74 focused evidence

Specification c9093a2df preceded the five failing public SDK cases at
154f6f277. Implementation 84745ea18 passed those five, the four ODS
regressions, focused lint, formatting and engine and server types.

The retained Apache POI files were read in memory only. For each
formula coordinate from the test-only oldWorkbook reader, compare
the public SDK result by sheet name, row and column with Object.is.
Repeat after ordinary XLSX export and import, then force recalculation
and count exact answers among the remaining live formulas separately.

| Workbook | Original caches | Import matches | XLSX matches | Live | Live exact after recalculation |
| --- | ---: | ---: | ---: | ---: | ---: |
| SimpleWithFormula.xls | 1 | 1 | 1 | 1 | 1 |
| IfFormulaTest.xls | 2 | 2 | 2 | 2 | 2 |
| FormulaEvalTestData.xls | 1416 | 1416 | 1416 | 899 | 888 |
| DGet.xls | 163 | 163 | 163 | 163 | 163 |
| testRVA.xls | 87 | 87 | 87 | 31 | 30 |
| StringFormulas.xls | 1 | 1 | 1 | 1 | 1 |

The 573 static answers need further token, shared and array formula
coverage. Forced recalculation in FormulaEvalTestData differed for
AVEDEV twice, DOLLAR six times, SUMPRODUCT, VALUE and FV (absolute
difference 0.0001220703125). In testRVA, VLOOKUP over PI differed.
These comparisons use the retained cache, including a workbook with
unidentified saving application. They do not establish Excel parity.
No protected corpus, thresholds or earlier comparison changed.

The first reader supports standard BIFF8 worksheets. Earlier BIFF,
complex names, embedded sheet streams, exact visual fidelity, native
Office comparison and full release checks remain open.

# SH-75 · Save an Excel 97–2003 copy

Add exportXls(copy, place) to the workbook session and XLS to the
spreadsheet download formats. Default to the whole workbook. An
optional worksheet name selects a single worksheet. Preserve existing
sharing, revision and copy rules and the original uploaded file. Do
not mutate the workbook, and produce deterministic bytes.

Before conversion, check each selected worksheet against 65,536 rows,
256 columns, 32,767 characters per cell and a workbook limit of 4,000
distinct used styles. Count styles before reducing their fidelity.
Reject overflow with a specific limit and no file. Reject unknown
worksheets, hidden data, active protections, unconfirmed values and
refresh-only exports. Leave ordinary XLSX and ODS behavior unchanged.

Write the Workbook stream as BIFF8 records inside OLE compound
storage. Keep sheet names and order, date system and number formats,
Unicode text, boolean, error and numeric values. Keep supported live
formulas, including references to included sheets, with saved answers.
For unsupported expressions and references beyond the selection,
retain current values and explain the loss. In a numbers-only copy
remove all formulas. Never include active content, external resources,
unselected sheets or private package parts. Explicitly disclose
omitted styling, layout, names and objects.

Check the actual binary output with the independent test reader,
then reopen and edit the file through the workbook API. Exercise
long text, unsupported expressions and limits independently.
Native Excel verification remains a separate release condition.

## SH-75 initial binary checks

The five cases in f020ae32d failed after specification 9a6844afb
because the session exposed no XLS export. At 8c015eb8a these five
and all nine focused reader and ODS regressions passed with lint,
formatting and strict engine and server types. These include long
Unicode text across BIFF continuations, the final legacy cell, each
dimension overflow, a 4,001-style import and a selected worksheet.

Across the six retained workbooks, immediate XLS export produced
1,094 live formula records. The independent oldWorkbook reader found
1,094 exact matches to saved answers. All 1,670 original answers
matched on reopen, including 576 frozen as values. Forced recalculation
exposed an additional three failures in DGet.xls. Rows 47–49 column B
changed to #VALUE! because the exported criteria lost their unresolved
field names. DGet.xls fell from 163 exact live answers on the XLSX
route to 157 exact out of 160 live on the XLS route. The three static
criteria still read #NAME? by themselves. This is a conversion defect
even though all immediate values matched.

## SH-75 unresolved criteria operands

Encode a valid unqualified field operand without a workbook or sheet
definition as a BIFF8 name with an empty expression and refer to its
one-based index from the cell formula. Preserve case-insensitive name
identity, arithmetic and comparisons. On reopen its standalone value
must remain #NAME? while DGET evaluates it against each database row.
A change to a matching row must update the caller. Never substitute
an unresolved name for an actual defined name or an external name.
Retain the earlier result and repeat the independent comparison.

## SH-75 field repair evidence

The initial attempt to type unbound criteria via setCells stopped at
the ordinary unknown-name refusal. Importing a synthetic worksheet
with field operands reproduced the XLS defect at 2bc0b26f4. Four
DGET results became errors after recalculation. The independent
reader could not find the unbound field formula in a separate case
with a real defined name.

At d08c94e60, 15 focused cases passed, including both new failures,
XLS conversion, named criteria, XLSX field handling, an edit and undo.
Engine and server types, focused lint and format passed. The independent
reader matched all 1,097 exported live records exactly against the
original caches. Reopening the binary copies matched all 1,670 answers.
Forced recalculation now matches all 163 in DGet.xls, including rows
47–49. The twelve earlier differences elsewhere and 573 cached-only
answers remain. This does not qualify native Office compatibility.

## SH-74 and SH-75 service and editor

Advertise XLS in the deployed spreadsheet provider, file recognition,
HTTP and MCP download contracts. Reject registration on other providers.
Use the normal upload, create, revision and retry path. Preserve the
original bytes, show conversion notes, and allow subsequent XLSX or XLS
download of the edited workbook. Allow a single worksheet name in place
for XLS. Check caller permissions, stale references, previous revisions,
read-only users and unrelated organizations at the service boundary.
Offer both workbook and current sheet XLS downloads alongside ODS and
the modern Excel options. Inspect actual downloads, including output
from a typed installed client, with the independent binary reader.

## Focused service evidence

The specification at 064b900af came before the provider and inventory
failures in fff5f1e48 and the missing live MCP format in 53ae2e777.
At 8ed406f59 the five registration and inventory tests, 27 browser and
database cases, focused formatting and lint and the three type projects
passed. XLS imports and edited exports were opened from the actual
downloaded bytes. The original upload remained byte-identical after
editing. The historical download and a current worksheet-only copy
were checked independently. Editor downloads came through the review
dialog. The installed client tests at 57f6f1705 passed for XLS and
ODS, including stale formula refusals for both copy modes. Shared
inventory assertions retain all previous formats and menu choices.

Remaining qualifications include native Excel, broader conversion
fidelity, benchmark performance and combined release checks. This
evidence is specific to the tested revision and synthetic examples.

## SH-74 shared formulas and hidden axes

A shared BIFF8 formula points to a worksheet-local definition. Apply
each relative row and column against the current cell using legacy
grid dimensions. Preserve absolute components, range endpoints and
independent saved answers. Require an explicit in-range formula
record. Never populate blank cells by expanding a rectangle. Keep
unsupported array expressions separate. Reject missing bounds and
invalid shared ranges. The three additional retained files
ex47747-sharedFormula, shared_formulas and SharedFormulaTest held 88
shared members with matching static answers and zero live members
before this change.

Preserve hidden row and column flags from ROW and COLINFO on the
converted sheet, including empty axes. Validate legacy bounds before
expanding column runs. A document with default-hidden rows cannot be
faithfully represented in this subset and should be refused. Preserve
the existing refusal to emit a legacy copy of hidden or protected
data. Verify the hidden flags independently in modern worksheet XML.

## SH-74 visible formatting beyond the last column

The retained FormulaEvalTestData.xls and named-cell-in-formula-test.xls
contain seven COLINFO records with zero flags and an inclusive ending
of 256. The reader dropped only presentation widths before the shared
formula work. Continue to ignore such visible width runs, without
creating another column or relaxing any check on a cell or hidden
column run. Keep invalid hidden ranges refused. Verify with a positive
synthetic control and rerun both files.

## SH-74 shared expression and visibility evidence

The three failures at 677ed9721 followed c27f0a7f3. The corrected
blank-cell assertion uses the SDK empty state. The observed stale
answers were 9.5 and 9 after an edit should have produced 16.5 and
16. Hidden row flags were absent. The first repair f21e09e03 passed
15 cases but refused two retained workbooks with visible trailing
widths. The added specification 70dbe097d and red cdb5ce0f1 precede
the visibility fix daf893402. All 16 focused XLS cases now pass,
including the unchanged invalid hidden-column check. Engine and server
types, focused lint and format passed.

Thirteen retained files include 1,766 original formula caches. All
matched after import and XLSX reopen. There were 1,104 live formulas
before this change and 1,254 after it. All 150 additional shared
members matched after forced recalculation, including 62 in
FormulaEvalTestData. Of 1,254 live results, 1,242 were exact. The
same 12 differences remain. The XLS writer refused TwoSheetsOneHidden
as specified. The other twelve XLS round trips preserved all 1,766
immediate answers and the same 1,242 exact live answers.

The following local Apache POI spreadsheet inputs were verified by
SHA-256 before and after the comparisons. No samples are distributed.

| Retained file | SHA-256 |
| --- | --- |
| SimpleWithFormula.xls | `73a99975b9ad250669bd49ffe2223ed50df8324775acfbc612740d38827913c9` |
| IfFormulaTest.xls | `c8a2cf41c7fff12fa223b76ecd62b5ca3c9f343cfc0bc9efe3b627040c06a772` |
| FormulaEvalTestData.xls | `c2040c1fac1088f1e112abef197ae1f9bcb03547861783b89c1d4281a42049d1` |
| DGet.xls | `9a3875f019a0a09b924ebca55da87a09060614fa352bcc49b30ca8ca76681ebe` |
| testRVA.xls | `9af1ad2b8c4146a019b3eff2b1c48a5b0cde3f2cf413ba5a8463dcfbb93692c2` |
| StringFormulas.xls | `9f628ae749ce976a408aa211025b5a6a0c906393f7e9d2cdd807f03449d20ce3` |
| ex47747-sharedFormula.xls | `392a5da284e65a7a68b1e7bf3acbd551026f33526c1fee1850178f0fee2923f4` |
| shared_formulas.xls | `cb2cbcd9c0cc4424622d36dd63596b963775c9921dfb196772f70622f2474ab1` |
| SharedFormulaTest.xls | `a4452bc616c909ddb11626e64d618d70617a0c2f252d40f1f8aedd3092e59cdc` |
| named-cell-in-formula-test.xls | `634f3f646dd532dea1f898db1cee93c022c0cc688ea8b5bb55de1d6ecfcc217a` |
| namedinput.xls | `0eb5bfa6befe5cef2b9687444ff4001ae901e9589ffcaf0af96a9a112c7f70e6` |
| TwoSheetsOneHidden.xls | `1fccc0922a322afff95176fb8781df10d07b5d537415f15a09b79bded7a71a0c` |
| SingleLetterRanges.xls | `2f70b43129876bda6049deb44e301ad65f2e5a806011a3969730d111ea64ca1f` |

## SH-74 and SH-75 workbook names

Keep unique, visible workbook names bound to absolute internal cells
or rectangles. Resolve the external-sheet index through an internal
book entry and a single ordinary worksheet. Preserve live formulas
through both XLS and XLSX. On a full XLS copy encode ordinary names
and unbound database fields as distinct kinds of entries. Exclude
names that point outside the selection, collide across scopes, are
hidden, or use unsupported definitions. Keep affected cell results
with conversion notices. A numbers-only copy carries no name records.
Do not export a hidden or unrelated definition to a selected sheet.
Test a changed source cell and an unrelated named range independently.

## Workbook name evidence

At 3e8591ca2 after b16095596 neither expected name token was present.
At 929fda143 both cell and area name records were present and formulas
using them still reacted to edits after XLS and XLSX reopening. All 18
focused tests passed along with engine and server types, lint and format.
The 13 unchanged sources retained 1,766 exact caches. The remaining
formula in named-cell-in-formula-test now stayed live and exact, raising
the total to 1,255 live with 1,243 exact after recalculation on both
output routes. Scope-specific names, relative names, expression names
and 511 frozen formulas remain unresolved.

## SH-74, SH-75 and FN-DOLLAR · workbook currency settings

A retained BIFF8 file has COUNTRY default 1 and current 44. Six
DOLLAR results use a leading pound sign, including a minus sign
before the pound sign on the negative result. Read the current
country only. Preserve US (1) and GB (44) currency display through
snapshots, binary copies and the workbook extension list in XLSX.
Existing workbooks without the setting retain US formatting.
Disclose other regions when imported and keep their existing
fallback. Do not infer a region from a cached answer or sheet title.
Read and write a supported calculation engine ID separately. Keep
the existing rules for recognized generations 12 and 15 only.

CMD-SPREADSHEET-SET-CALCULATION remains version 1. Add optional
currencyRegion taking US or GB to setCalculation, expose it through
How this file calculates, and keep editor permissions, invalid input
refusals, undo, redo and recalculation of dependent cells. This choice
affects DOLLAR text in the SDK. Excel uses its own regional settings
when recalculating. Preserve unrelated workbook extensions. Verify
both signs, grouping, decimals, unchanged defaults and override.

### Currency comparison and remaining recalculation holds

At 21fbf051a the three engine cases failed. The current country
was ignored, changing it was refused and an unsupported country had
no warning. At 9f20ef61e the server refused the same edit. With
f1504fa75 the 41 focused engine checks, 5 browser checks across
4 files and 1,084 original formula and edit checks passed. Focused
engine, server and browser type checks, lint and format passed.

All 13 retained XLS hashes above were identical after the trial.
Import and converted XLSX reopening reproduced 1,766 of 1,766
cached results. Forced recalculation now matched 1,249 of 1,255
live results, up from 1,243. The six additional matches were
British DOLLAR results. The 12 files eligible for XLS export
reproduced both counts on binary reopening. TwoSheetsOneHidden
was still refused. The 511 frozen results are cache evidence only.

Six live differences remain. FormulaEvalTestData.xls has two
empty AVEDEV results, one SUMPRODUCT coercion, one VALUE parsing
difference and one FV difference of 0.0001220703125. testRVA.xls
has one scalar VLOOKUP error difference. The BIFF8 recalculation
generation for the AVEDEV cases falls outside the two recognized
generations. Do not infer the newer identity from the matching
formulas in FormulaEvalTestData_Copy.xlsx. No reference, precision
rule or native release qualification changed. UK and US currency
formatting apply to SDK DOLLAR only. Native recalculation can use
the local Excel region.

## SH-74, SH-75, FN-DOLLAR and FN-VALUE · currency input

In FormulaEvalTestData.xls the current country is 44. At L436 the
DOLLAR call takes J434:J437 as a value. The intersecting J436 is
pound-denominated text, identical to the saved result. The argument
of VALUE at E1484 is a dollar-denominated literal. Its independent
saved result is #VALUE!. Forced calculation at 1381b4ac8 returns
#VALUE! at L436 and a number at E1484.

Recognize pound-denominated numbers for DOLLAR and VALUE when the
workbook uses GB. Reject a foreign currency symbol instead of silently
changing units. US and unspecified workbooks retain the existing dollar
interpretation. Keep the existing number grammar for grouping, signs,
parentheses and surrounding whitespace. Reject doubled or mixed marks.
Ordinary numbers, noncurrency text, date parsing and unrelated numeric
functions retain their previous behavior.

Apply the region from the imported current country until explicitly
overridden by setCalculation. Both functions must invalidate their
cached results when the region changes. Preserve that change through
undo, redo, XLS export, XLSX conversion and subsequent edits. Check
scalar and spilled arguments without changing function discovery or
the contracts for editing workbook settings.

The How this file calculates dialog and the setCalculation field
description should identify both affected functions. An editor change
to GB must be observable from HTTP and MCP. A caller with read access
can inspect the results and cannot change the setting. A later agent
edit to US and its undo must restore the correct region-dependent
answers.

### Regional input comparison

At dfb199409 all three engine cases failed. DOLLAR and VALUE
accepted US amounts in a GB workbook and rejected GB text. This
also affected spilled inputs. The browser at e99852115 found no
label naming both functions. At 584a53c13 all 715 focused file and
calculation checks and 5 browser checks passed. The browser changed
the region, observed both results through HTTP and MCP, refused a
viewer change, then reversed an agent change. Engine, server and
browser type checks, lint and format passed. The initial proof
omitted the shared parser from the XLS claim. After linking the
affected sources all seven histories and 76 file digests passed.

All 24 source hashes stayed unchanged. Both L436 and E1484 now
match their independently saved answers after forced calculation
on both conversion routes. On 23 readable inputs, all 2,234 initial
values matched. Binary output remained available on 22 files and
preserved all 2,234 compared values. TwoSheetsOneHidden.xls remains
refused. Forced calculation now exactly matches 1,846 of 1,862
live formulas. There are 187 cache-only formulas, including three
in XLSB. The remaining 16 differences are two AVEDEV, one DEVSQ,
eight paired sums, INTERCEPT, TAN, SUMPRODUCT, FV and VLOOKUP.
No reference or native qualification changed. Currency handling
outside DOLLAR and VALUE is unchanged.

## SH-74 and SH-75 · Real older workbooks

Formula cells are read under every record number that programs used for them, because a skipped cell is lost data. Charts inside a sheet are skipped with their own cached cells. Chart and macro tabs are left out, the import says how many, and links between the remaining sheets still find the right one. A file that holds one copy for Excel 95 and one for Excel 97 opens at the newer copy. A last sector without its padding is accepted only when no byte of the workbook itself is missing. A column range may name one column past the last, as the format allows, and then ends at the last column.

A circular model keeps its iteration switch, count and limit, and every workbook keeps its calculation mode and its precision, in both directions. Formulas come back with the brackets that they had: brackets are added only where the stored order needs them. Currency and accounting formats are written with their code, because their numbers mean something else in another region. A sheet name that Excel does not allow is refused with the advice to rename it, before a copy is made that nobody can open.
