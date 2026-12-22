# SH-76 · Explicit worksheet text settings

## Scope

The existing CSV and TSV paths and evidence remain in [delimited workbooks](delimited-workbooks.md). Keep unchanged automatic detection on earlier requests. Make the delimiter, encoding and number locale independently inspectable for configured transfers.

Use optional `delimited` settings on spreadsheet creation from a delimited upload and on CSV or TSV download. For an explicit import require a delimiter of `comma` or `tab`, an encoding of `utf-8` or `utf-16le` and a locale of `en-US` or `de-DE`. On export the CSV or TSV format sets the delimiter. Include the same controls on the public workbook SDK and the Download menu. Ordinarily a BOM determines the encoding when one is present. Explicit UTF-8 may have a BOM or none. Require the little-endian mark for explicit UTF-16LE. Reject mismatched or malformed encoding, invalid surrogate pairs, conflicting separator declarations and incompatible file kinds or destinations. Never ignore an explicit setting.

Use a period decimal mark with comma grouping for en-US and a comma decimal mark with period grouping for de-DE. Preserve identifiers with leading zeros and numeric-looking literal strings. Only stored formula results are exported. Guard active-looking text. Text imports never create formulas. Preserve paired quotes, blank fields, embedded newlines, separators and Unicode, including characters outside the basic multilingual plane. Keep the current limits and all approval checks for stale results.

## Verification

Use the same first worksheet containing decimal numbers, a literal decimal string, a leading-zero identifier and a result. Compare independent expected bytes for both separators and encodings. Reopen each configured download, confirm types, verify quoted decimal fields and distinguish 1.234 from 1234 in the two locales. Refuse an invalid input before creating or downloading a workbook. Confirm authorization, retry and history isolation, unchanged original revision, the installed SDK, HTTP and MCP, and an actual editor download. Retain the previous automatic import, standard PDF and Office outputs and ordinary quick downloads.

## Explicit editor import

Keep the ordinary Upload files command and drag-and-drop behavior automatic. Offer Import worksheet text separately in New for a writable folder. A person chooses the separator, encoding and number format before selecting one or more CSV or TSV files. Cancel leaves the folder unchanged. Apply the chosen options only to that selection. Existing upload failures stay visible. Use the authenticated import path with the chosen destination. Verify that explicit tab selection wins over a misleading CSV extension, locale choices survive reopen and an imported formula-looking field remains literal.
