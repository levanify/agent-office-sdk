# BINDING-1 · Shared category data and identity

[Registered BINDING-1 and REFRESH-1 through REFRESH-7](../../../coverage/specifications.json) · [Appendix C.5](../../../coverage/expanded-plan.md#c5-sheet-linking-and-refresh) · SH-55, SL-32, SL-33, GROUP-U01 · H03, H04, H09, H16

## Contract for Sheets, Documents, Decks and addins

A person or agent selects a permitted range, checks the role mapping and previews changes before refresh. Keep the existing Link and LinkFeeds records and the LinkedRange provider. Addins resolve the destination using the host chart anchor and discover the host edits. A workbook embedded on download is a copy. It cannot grant access or establish a live binding.

| Owner | Input and output |
| --- | --- |
| Main | Authorize organization, source artifact and destination for each read and commit. Supply one calculated revision per source, mark, freshness and resolved address via Context.linked. Extend LinkedRange with stable sheet and range or table identity, ordered row and column keys, visibility and typed error information for cross-file use. |
| Sheets | Provide values, displayed strings and formats at the same revision. Keep stable row and column keys through moves. Identify fixed, structural, growing and calculated ranges. Keep hidden or filtered entries distinct from blank, numeric zero and error. |
| Charts | Map feeds by part, series number, orientation and level. Bind categories by source row key and series by column key, swapping for across. For explicit ids use a unique nonempty key per point. Persist the chart's row key and series number independently of source order. Match manual names, fills, labels and anchors by those identities. |
| Host and addins | Present role, hierarchy, dates, values, unit, percentage base, formatting ownership and visibility. Keep A1 and captions for display. Preview ambiguity, dropped keys and changed units before replacement. Report revision, freshness, warnings and status through the authorized object. |

## Acceptance and failure

Reorder duplicate captions with unique IDs, then refresh and reopen. The highlighted mark follows its key and manual series formatting survives. Exclusion removes the mark from layout without fabricating a zero. Preserve holes and report errors distinctly. Refuse duplicate or absent required keys, inconsistent lengths, stale authority, unsupported roles and incompatible mappings atomically. Never guess identity from a repeated caption. Existing unkeyed files retain their original interpretation. New cross-file mappings require stable identities or review.

Refresh manually by default. Recheck binding version and source revisions before one undoable change per reporting group. Deduplicate retries. Reject conflicting changes and preserve independent edits. Revert restores the previous snapshot and pauses automatic updates. Read only once per source revision and index keys in linear time. Refresh never writes upstream. Apply host redaction to cached values, history, exports, thumbnails and source names. Never use an inaccessible cache. Native Office verifies the editable local copy separately.

This is the integration contract. Provider extensions, authorization and group transactions require main. Sheet key and visibility propagation require Sheets. The existing feed fields alone do not certify those obligations.

## Explicit category IDs

For addChart and setChartData, allow data.ids alongside artifact, labels, optional outerLabels and series. Each role is a linked row or column of equal length from the same revision. Use one chart-wide ids feed with no series numbers, distinct from a point feed owned by one XY series. Store source IDs only in authorized link metadata. Never put them into displayed data or the embedded worksheet. This path works before automatic provider keys are available.

At refresh and same-source replacement, index prior source IDs against the saved chart row keys. Allocate fresh keys for additions and retire deletions. Check missing values against the matching prior ID. Keep a true zero distinct from a blank after a reorder. Replacing the source file cannot transfer marks just because an ID or caption coincides. Reject unsupported transformations, duplicate IDs, blank IDs, mixed literals and mismatched lengths. Use setChartData to replace the mapping as a whole. A request for one series cannot install a second category mapping.

## Independent XY and size feeds

The same owner, revision and undo requirements apply to setChartData and updateLinks for scatter and bubble charts. A user or agent can replace the whole set of role ranges or refresh it in place. Resolve each ID range to the persistent series number, independent of the order of the supplied groups. Match old point keys only within that series, source artifact and ID range, including a tracked move of the original link. Allocate fresh keys for a different file, a different ID range or a new point. Never transfer labels by repeated display name, changed X coordinate or row position when keyed data is supplied.

Test two grouped series with identical IDs across groups, duplicate display names and changed coordinates. After source and group reorder, inspect the correct point style in the reopened PPTX. Check retry and undo, fresh IDs on a source replacement, and duplicate-ID refusal without partial mutation. In keyed refresh compare numeric X, Y and bubble size by identity. Allow a pre-existing gap to move with its point. A numeric value, including zero, becoming blank for a retained point must refuse the refresh even when the blank stays at the same row index. An explicit replacement may accept the revised values. Retain positional behavior for legacy unkeyed data. Index IDs in linear time per group. No new endpoint or storage format. Desktop Edit Data, cross-file structural keys and group transactions remain external dependencies.
