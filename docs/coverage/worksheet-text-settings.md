# SH-76 · Explicit worksheet text settings

## Scope

The existing CSV and TSV paths and evidence remain in [delimited workbooks](delimited-workbooks.md). Keep unchanged automatic detection on earlier requests. Make the delimiter, encoding and number locale independently inspectable for configured transfers.

Use optional `delimited` settings on spreadsheet creation from a delimited upload and on CSV or TSV download. For an explicit import require a delimiter of `comma` or `tab`, an encoding of `utf-8` or `utf-16le` and a locale of `en-US` or `de-DE`. On export the CSV or TSV format sets the delimiter. Include the same controls on the public workbook SDK and the Download menu. Ordinarily a BOM determines the encoding when one is present. Explicit UTF-8 may have a BOM or none. Require the little-endian mark for explicit UTF-16LE. Reject mismatched or malformed encoding, invalid surrogate pairs, conflicting separator declarations and incompatible file kinds or destinations. Never ignore an explicit setting.

Use a period decimal mark with comma grouping for en-US and a comma decimal mark with period grouping for de-DE. Preserve identifiers with leading zeros and numeric-looking literal strings. Only stored formula results are exported. Guard active-looking text. Text imports never create formulas. Preserve paired quotes, blank fields, embedded newlines, separators and Unicode, including characters outside the basic multilingual plane. Keep the current limits and all approval checks for stale results.

## Verification

Use the same first worksheet containing decimal numbers, a literal decimal string, a leading-zero identifier and a result. Compare independent expected bytes for both separators and encodings. Reopen each configured download, confirm types, verify quoted decimal fields and distinguish 1.234 from 1234 in the two locales. Refuse an invalid input before creating or downloading a workbook. Confirm authorization, retry and history isolation, unchanged original revision, the installed SDK, HTTP and MCP, and an actual editor download. Retain the previous automatic import, standard PDF and Office outputs and ordinary quick downloads.

## Explicit editor import

Keep the ordinary Upload files command and drag-and-drop behavior automatic. Offer Import worksheet text separately in New for a writable folder. A person chooses the separator, encoding and number format before selecting one or more CSV or TSV files. Cancel leaves the folder unchanged. Apply the chosen options only to that selection. Existing upload failures stay visible. Use the authenticated import path with the chosen destination. Verify that explicit tab selection wins over a misleading CSV extension, locale choices survive reopen and an imported formula-looking field remains literal.

## Using explicit settings

Choose **New → Import worksheet text** to pick a separator, decimal convention and encoding before selecting files. Choose **Download → Text file settings** to save the current sheet using the same controls. Explicit settings apply only to that selection. The ordinary Upload files and direct CSV and TSV download commands keep their previous behavior.

For example, an account list saved as UTF-16LE with tab separators may contain both the amount `1.234,50` and the identifier `0012`. The German setting decodes those fields as the number 1234.5 and the string `0012`. Text beginning with an equals sign is literal. The exporter guards it against accidental formula execution. Use a workbook format when formulas, styles, multiple sheets or controls must be retained.

```ts
const settings = { encoding: 'utf-16le', locale: 'de-DE' } as const
const delimited = { ...settings, delimiter: 'tab' } as const
const book = workbooks.importOffice(bytes, 'Accounts.tsv', host, delimited)
if (isRefusal(book)) return book
try {
  return book.exportDelimited('tsv', 'Sheet1', settings)
} finally {
  book.dispose()
}
```

For an authorized upload send the same `delimited` object with the ordinary spreadsheet `create` action and an upload ID in `from`. For a download use `format: 'tsv'` or `format: 'csv'` and `delimited: settings` without a delimiter field. The existing role, revision, stale-number and private workspace rules still apply. A provider which does not implement configured imports and exports refuses these requests. Suspicious or damaged explicit encodings do not fall back to automatic detection.

## Evidence

The original SH-76 CSV and TSV coverage remains recorded. Revision `e82b28520` reproduced an ignored encoding choice, an ambiguous separator and acceptance of a conflicting mark. Revision `df5d3c30f` reproduced the two service refusals. Revisions `c88adecf1` and `3953f3a3a` reproduced the absent menu choices on the real worksheet and folder screens. The original receipts and every earlier transport observation are retained. A supplementary local session test initially treated an empty cell as a null value. The SDK represents an empty cell without a value field. The final test compares every cell against the original state on both undo and redo.

Only dot and comma decimal conventions and the two listed encodings are configurable. Explicit UTF-16LE requires a BOM. Dates continue to use the existing calendar parser. Delimited files do not carry general formatting, arbitrary locale conventions or a workbook’s protection model. Native Office, performance and combined release checks remain separate.

Revision `86c4f9d04` matched all 33 pre-existing observations and 69 additional configured transfers on the installed action client, HTTP and MCP. It also matched all 57 prior SH-83 observations. The focused validation across the implementation included 70 distinct passing cases, 80 executions including reruns and 1,248 assertions. Browser checks covered the two configured commands, cancel and reload, and both original menu inventories including ODS. The affected strict type, formatting and lint checks passed. The shared integration still requires its own verification.
