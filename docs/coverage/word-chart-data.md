# DO-41 · H03 and H09 · Word chart data

Users inserting a chart must be able to edit its underlying data, choose series roles and refresh a linked spreadsheet while keeping the chart and its embedded workbook consistent. Preserve the existing command schemas, chart examples and chart family support. Use the shared chart panel for the document's own charts.

## Concurrent drafts

When a browser editor types into the chart grid, retain the original data and link state for the lifetime of the draft. A subsequent change to the underlying labels, values, series, layout of the data or link binding makes the draft stale. Keep the user's input visible. Prevent sending the stale draft and explain the change. Offer an explicit way to reload the current data. Never overwrite a later edit implicitly or discard a draft because the new source has a different row or column count. Unrelated edits and chart title changes alone do not invalidate the numbers.

Test on the real browser with an independent agent changing the underlying values. Check both an equal-size replacement and a longer series. Use a visible revision signal and inspect the exported package before and after saving the new data. Reopen the document and inspect the native chart cache and embedded workbook independently. Check the same command over the installed SDK, HTTP and MCP including discovery, approval, denials, rollback, retries and undo.

## Links

Exercise a chart with a linked spreadsheet range, distinguish row and column layouts, change the source and refresh with access. Check the updated values in the saved file. Refuse stale or denied updates. Keep unsupported chart imports, native Word validation, high-load timings and unrelated chart families separate from the observed coverage.

## CMD-DOCUMENT-UPDATE-LINKS

A reviewer can pin every selected spreadsheet to the revision they inspected. Accept the same optional sourceRevisions array as a slide refresh on document.updateLinks. Every selected source appears exactly once with its artifact ID and a nonnegative integer revision. Refuse a missing, extra, duplicate or stale source. Only explicit link selections accept a review. Refuse the entire update before any values change if one source fails review. Retain the source access check on each refresh. Unpinned links continue to work.

Check two charts with distinct sources. Change both source values and retain one old revision. Verify both charts still show the original data after refusal. After reviewing both revisions, refresh both together, verify displayed data and undo the change. Exercise the existing Decks path against the identical schema.

## Verification on f6de3ebc9fa160322100b6cdc99299f6ea3f9236

- Draft reproduction 194866ce left save enabled after a remote same-size replacement. The focused browser now keeps the typed value through same-size and larger replacements, allows an unrelated title edit, requires an explicit reload before saving and checks both the Word chart and the embedded workbook.
- The initial source-switch probe 695c47cd stopped at the spreadsheet picker. Selecting its combobox by accessible name in 972aa6f0 reached the independent stale-save assertion and reproduced the issue with identical values on different sheets. After reloading, a refresh followed the second source.
- The Word client comparison on 69f880f0 exposed the missing revision selector. Isolated failure dea4f2e0 refused a valid two-source review. Both hosts now use the existing Decks source revision schema. A changed, missing, repeated or extra source and an unbounded selection leave both original values intact. A current review updates both values together and undo restores both.
- The first return-file check assumed a numbered chart filename. Word documents use relationship targets that can contain persistent IDs. The final check follows those relationships, extracts the embedded workbook and separately checks the chart cache and worksheet. All nineteen supported plot families reopened after editing. The installed SDK, HTTP and MCP each matched seventeen independent expectations including retries, access, stale document and source revisions, rollback, transposition and reimport.
- The focused suites passed 184 tests across 18 files with 901 assertions. Engine, server and browser types, lint and formatting were checked under Bun 1.5.0. The integration owner records command schema revisions and shared coverage pins. Native Word, external interoperability, performance, full release verification and unsupported imported chart families remain outside this evidence.
