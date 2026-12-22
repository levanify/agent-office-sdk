# DO-25 · Line numbers in print layout

## Contract

Use document.setSection for one section, a place inside it, or all sections. An omitted lineNumbers leaves the section unchanged, null removes the setting, and an object specifies a positive display interval (step), first number (start) and restart rule (page, section or continuous). Integer command values range from one through 32,767. Preserve unrelated section settings and imported number distance. The Page panel uses its existing section scope. Exclude a selected paragraph using document.setParagraphStyle with style.suppressLineNumbers, or remove that override with null. A suppressed paragraph remains editable. Its lines neither advance the count nor receive numbers.

Count body line fragments after page and column breaks have been resolved. Exclude cell lines and running stories. Include wrapped fragments of the same paragraph. Draw multiples of step on the corresponding baselines in the margin without inserting text, changing selection offsets or disturbing pagination. A page restart applies at a physical page boundary, a section restart also works on a shared page, and continuous numbering resumes from the prior enabled section. Keep continuous reading mode free of print annotations.

## Acceptance

Start the annex at seven with a skipped paragraph. Reflow text before the next page and check the new first number there. Compare page and section restarts, a non-unit interval, the continuous setting, suppression, undo, redo and a DOCX export and reopen. Reject an invalid interval atomically. Check imported section numbering and the absence of numbering in body text.

Expose the effective section rule and paragraph suppression through fetch object. Preserve older replies, reject malformed values, and permit additional response fields. In an actual browser edit a selected section, exclude a paragraph and check retained settings. In isolated installed SDK, HTTP and MCP sessions compare independent expected results for discovery, section scope, exclusions, retry, rejection, undo and unauthorized access. Keep native Word, measured performance and full release checks separate.
