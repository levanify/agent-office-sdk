# SH-79 · OpenDocument spreadsheet exchange

Import a workbook named with the ODS extension through the usual
workbook import boundary. Offer ODS explicitly for whole-workbook
download and through the session SDK. Keep the default Excel writer
and the original uploaded file separate. Use the existing reader,
copy, sharing and download permissions, revision and retry checks.

Accept bounded OpenDocument spreadsheet packages with the correct
media type, manifest and spreadsheet body. Resolve XML namespace
aliases and the OpenFormula prefix by URI. Keep table order and
names. Read empty row and column runs sparsely. Expand repeated data
within the workbook dimensions and a budget of 200,000 populated
cells. Reject invalid counts, invalid scalar data, ambiguous table
names, signed or encrypted packages and oversized expansions before
building a partial workbook. Never evaluate external references,
scripts or unrecognized formula dialects.

Keep numbers, literal text, booleans and dates. Translate local and
cross-sheet A1 references, absolute anchors, arithmetic, common scalar
and aggregate OpenFormula functions and workbook named ranges.
Translate repeated formulas relative to the initial cell. Preserve
quoted strings and escape text, even when it resembles a formula.
Recalculate after edits and after undo. Write dates as typed ISO
dates and include display styles. Preserve unsupported formulas only
as clearly reported cached values when available. Report losses
including unsupported formatting, drawings and names. Never promote
a stale workbook to a current copy, expose hidden material by
flattening it or discard an access policy to enable download.

Write an ODS ZIP with its uncompressed first media type entry, a
manifest, and namespace-qualified content. Test independent input,
SDK modification, deterministic output, inspection of exported parts,
fresh import, repeated cells, sparse limits, invalid packages and
numbers-only output. Verify generated artifacts independently. Keep
the third-party application comparison, complete service and editor
coverage, performance and integrated release evidence separate.

## Local evidence

Specification 19799636 preceded four failures in dd228c55f. The first
fixture run at 16c8a1319 also failed four assertions. Its type annotation
triggered a strict lint error when the method became available. Retained
that local revision and repeated the same cases with only the adapter
type corrected, against the original implementation.

Implementation 635c0bbf3 passed all four SDK cases with 46 assertions.
The focused run passed 41 cases including CSV, workbook sessions,
batch revision, formula explanations, transfer, registration and
refresh. Engine and server type checks and targeted format and lint
passed. These are development checks.

On this machine, the unchanged Apache POI SampleSS.ods at SHA-256
`a551ef35d3faddae4bf135960bde419f4a0140f9398c2218614b089ae8a4b46f`
opened, recalculated, exported and reopened. Its three sheets,
eleven string cells, four numeric cells and single formula matched
the independently counted input. One warm observation was 13 ms.
This isolated observation is not a performance qualification.

A separate synthetic two-row workbook with inputs 15 and 25,
a 2024-02-29 date, an Amounts range, a sum and a mixed-reference
product produced 1,270 bytes at SHA-256
`5535c39930c984e20e5013158f40d29719a78f19cebbe843ce90bc89e93b70ec`.
An independent Python ZIP and namespace-aware XML reader checked
the media type, compression, CRC, manifest, sheet name, date value,
absolute named range, formula text and cached results of 40 and 375.
No external application ran. Keep third-party application compatibility
and full fidelity open. The translator supports local and qualified
A1 references, selected functions and workbook range names. Styles
beyond dates and times, local names, charts, objects, macros, advanced
formulas and layout are outside the demonstrated conversion set.

## Service and editor

Use the installed spreadsheet provider and existing upload, create
and download actions. Register ODS filename recognition and the
download format so typed clients and MCP discovery agree. The format
requires a workbook and omits place, slides and refresh arguments.
Reject moved linked values before providing an ODS copy. Return the
ordinary revision, media type, filename and conversion notes with the
download. Match owner, viewer, previous-revision and tenant rules,
including attempts to reuse a prior upload request. A numbers-only
copy contains no formulas. Reimport into a distinct workbook and
recalculate on edit. Append OpenDocument spreadsheet (ODS) to Download, preserving the order of every prior command. Add ODS to the exact provider endings list.
Review the same conversion caveats before saving, with no intervening
edit or revision change.

The sixteenth recognized file ending, ODS, requires a spreadsheet
provider with a writer for that format. Refuse an incomplete or
wrongly typed registration before any user file can be opened.
Keep all existing formats and retain support for providers without
Office format handlers.

## Service evidence

The unimplemented download format failed discovery on d973df243.
Provider registration accepted an incompatible text provider and the
sixteenth format was missing at 85a1c3fc3. Earlier unshared attempts
199d12a4b and 69e697086 retained those failures locally. The final
fixture narrowed both existing handlers explicitly so TypeScript
could check the same registration through the callback. Keep the
complete local output separately, including the serialized provider
returned before the fix.

With fee681baa, the three provider modules passed all 7 cases.
The existing service suite passed all 20 cases, and 6 browser cases
passed, including a real edited ODS download after an HTTP and MCP
round trip. The independent exact ending and menu lists preserve the
five prior entries in order. All other case tokens were checked
against the earlier files after allowing for formatting. Strict
engine, server and browser types and focused format and lint passed.

These results cover the synthetic files and local service. Keep
combined discovery registry, built package installation, native
office interoperability, measured performance and release gates open.

Follow-up 941b608bf verified the offline packed core client with its
strictly compiled consumer. A viewer opened the active ODS copy.
Older revisions required an editor or owner, and another organization
received no file. A changed input to an external calculation blocked
both formula and numbers-only ODS copies, with no download link.
The focused case passed in 4.12 seconds, alongside strict server types
and test lint and formatting. This covers the installed action client.
Separate complete distribution and release checks remain outstanding.

## SH-79 · Calculation settings and sheet names

A copy carries the iteration switch, step count and largest difference of a circular model, and whether numbers calculate as shown. An import reads the same settings and refuses values outside the limits of the workbook. ODS has no place for the calculation mode. A sheet name that Excel does not allow is refused with the advice to rename it.

## SH-79 · Number formats and functions

A cell keeps its number format in both directions: percentages, amounts with their symbol, grouping and scale, scientific numbers, fractions, dates, times, elapsed times, colours, and sections for negative, zero, text or a stated condition. The saved text of a cell is the text that a person saw. On import the format comes from the cell, its row, its column or a parent style, also when it is stored apart from the content. A time of day is read as a fraction of a day and a malformed one refuses the file. A format without an equal in the other file is dropped with a notice and the value stays.

A formula stays live when both files define the function in the same way. OpenDocument has its own names for some of them, and newer functions carry the name of their vendor. A function that shares a name but not a meaning, such as CEILING for negative numbers or FINV, is never taken for the other. References to text that hold an address, results that spill, and functions unknown to OpenDocument stay as their last value with a notice. Whole rows and columns are references like any other. A file with criteria or lookups says that wildcards are in use, because its readers otherwise take them for ordinary characters.

## Layout and hidden parts

An ODS copy keeps column widths, row heights and merged cells, and an
ODS file from another program brings them in. A value under merged
cells stays. Automatic row heights are not taken over. Merged cells
that overlap or leave the sheet are refused.

Hidden rows, columns and sheets stay hidden in both directions. Rows
that another program filtered or folded become hidden rows. A note on
opening and on saving says that their content stays in the file and
that anyone who opens it can show them. More than 100,000 hidden rows
in one run are shown, with a note. A file that hides every sheet opens
with its sheets shown. Protected sheets, a locked structure and sheets
that only code can show are still refused.

On 23 December 2026 Excel for Mac 16.118 opened a copy without a repair
message and showed the widths, heights, merged cells, number formats,
formulas and error values as expected. LibreOffice kept a hidden row,
column and sheet of a second copy.

Excel first showed the hidden row of a copy and asked to repair a copy
with a hidden sheet. One suspect per file found both causes. A hidden
row needs a row style with a height, and a hidden sheet needs a table
style that names a master page. A copy with both opened without a
question: a hidden row, two hidden rows with values, four empty ones
written as one, two rows hidden by a filter, a column, a sheet and
merged cells.
