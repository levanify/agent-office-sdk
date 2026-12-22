# DO-25 · Line numbers in print layout

## Contract

Use document.setSection for one section, a place inside it, or all sections. An omitted lineNumbers leaves the section unchanged, null removes the setting, and an object specifies a positive display interval (step), first number (start) and restart rule (page, section or continuous). Integer command values range from one through 32,767. Preserve unrelated section settings and imported number distance. The Page panel uses its existing section scope. Exclude a selected paragraph using document.setParagraphStyle with style.suppressLineNumbers, or remove that override with null. A suppressed paragraph remains editable. Its lines neither advance the count nor receive numbers.

Count body line fragments after page and column breaks have been resolved. Exclude cell lines and running stories. Include wrapped fragments of the same paragraph. Draw multiples of step on the corresponding baselines in the margin without inserting text, changing selection offsets or disturbing pagination. A page restart applies at a physical page boundary, a section restart also works on a shared page, and continuous numbering resumes from the prior enabled section. Keep continuous reading mode free of print annotations.

## Acceptance

Start the annex at seven with a skipped paragraph. Reflow text before the next page and check the new first number there. Compare page and section restarts, a non-unit interval, the continuous setting, suppression, undo, redo and a DOCX export and reopen. Reject an invalid interval atomically. Check imported section numbering and the absence of numbering in body text.

Expose the effective section rule and paragraph suppression through fetch object. Preserve older replies, reject malformed values, and permit additional response fields. In an actual browser edit a selected section, exclude a paragraph and check retained settings. In isolated installed SDK, HTTP and MCP sessions compare independent expected results for discovery, section scope, exclusions, retry, rejection, undo and unauthorized access. Keep native Word, measured performance and full release checks separate.

## Focused evidence

On `6c0ae253`, the imported document [showed no line numbers](evidence/do-25-6c0ae253-line-counters-red.json) and the reply schema [accepted an invalid interval](evidence/do-25-6c0ae253-line-reply-red.json). On `35d32ef181589f0a16791f281798a08f1aace358`, both cases passed. The annex used explicit line breaks, skipped the Aside and showed 7, 8, 9 on the first page and 10, 11 on the next. Inserting another paragraph moved 10 onto the next page with 11 and 12. Switching to page restart or an interval of two changed the margin labels, leaving the document text intact.

The browser edited the second section, suppressed the selected paragraph, reloaded and turned numbering off. The [integration report](evidence/do-25-35d32ef1-integration.json) binds [24 normalized results](evidence/do-25-35d32ef1-observations.json) across the installed client, HTTP and MCP. Nine focused cases including the DO-13 replay passed with 106 assertions. A further 145 related cases passed with 558 assertions, including every document edit example, history display, page layout, paragraph inspection, task and list controls. Engine, browser and server type checks, lint and formatting passed.

Keep this row partial. Native Word must confirm the stored start convention and number placement. Direct comparisons for natural wrapping, joined sections, table exclusion and very narrow margins remain open, as do isolated performance measurements, joint contract registration and the final combined checks.

## Shared pages and narrow margins

Count naturally wrapped body lines once per line. A table between paragraphs contributes no numbers. Starting a second section on the same page resets section numbering, but keeps page numbering running. Preserve these results on reopening the DOCX.

Keep line numbers off the body, preceding columns and column separators. Measure the label before drawing it. Compress the spacing when the digits fit the available margin with a point of clearance. If the label cannot fit on the left of the last column, use the right margin and report the placement change. If neither side has room, report the missing label while advancing its count. Preserve body text position, pagination and the stored settings so that widening the margin restores the original display.

## Margin and flow evidence

The initial trial at `7263945b` reproduced both collisions. At `c26f7272` the focused run passed, but the test compiler found that the separate table case omitted two explicit options. The fixture now supplies the same header and total defaults. The isolated rerun at `48231af448f36c76383a89b4fae0bd9237fe4b3a` reproduced both failures with the corrected test. The [left margin case](evidence/do-25-48231af4-margin-red.json) began the five-digit label at zero with text three points away. The [two-column case](evidence/do-25-48231af4-gap-red.json) placed the label inside the previous column at 164.97 points. The natural wrap, table and shared page case passed before the repair.

At `f951c694dac79496c0bfbec75c726e35cfa6035b` the measured label used the free right margin in both failing cases. The page reports a placement warning, and a narrower page with neither margin available omits the label with an explicit warning. Widening the left margin restores the label. Reopening the DOCX kept the rendered positions. Both sections fit on one page. The first two lines of wrapped text and a paragraph after a table carried 7, 8 and 9. The next section showed 7 for a section restart and 10 for a page restart.

The replay passed 61 tests in 25 files with 368 assertions. This includes the linked regression cases for DO-17, DO-18, DO-20, DO-22 and DO-23 and the [24 client results](evidence/do-25-f951c694-integration.json) checked against their previous expectations. The inherited PDF engine declarations still require verification on the combined revision. Native Word layout comparisons and performance qualification remain open.
