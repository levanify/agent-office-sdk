# DO-41 · H03 and H09 · Word chart data

Users inserting a chart must be able to edit its underlying data, choose series roles and refresh a linked spreadsheet while keeping the chart and its embedded workbook consistent. Preserve the existing command schemas, chart examples and chart family support. Use the shared chart panel for the document's own charts.

## Concurrent drafts

When a browser editor types into the chart grid, retain the original data and link state for the lifetime of the draft. A subsequent change to the underlying labels, values, series, layout of the data or link binding makes the draft stale. Keep the user's input visible. Prevent sending the stale draft and explain the change. Offer an explicit way to reload the current data. Never overwrite a later edit implicitly or discard a draft because the new source has a different row or column count. Unrelated edits and chart title changes alone do not invalidate the numbers.

Test on the real browser with an independent agent changing the underlying values. Check both an equal-size replacement and a longer series. Use a visible revision signal and inspect the exported package before and after saving the new data. Reopen the document and inspect the native chart cache and embedded workbook independently. Check the same command over the installed SDK, HTTP and MCP including discovery, approval, denials, rollback, retries and undo.

## Links

Exercise a chart with a linked spreadsheet range, distinguish row and column layouts, change the source and refresh with access. Check the updated values in the saved file. Refuse stale or denied updates. Keep unsupported chart imports, native Word validation, high-load timings and unrelated chart families separate from the observed coverage.
