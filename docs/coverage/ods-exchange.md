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
