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
