# SH-80 · Worksheet PDF review

A PDF is used away from the workbook. A coloured triangle alone
does not explain the state of a number. When an input changes and
the workbook marks a displayed result missing, out of date or
possibly old, label the affected page visibly. Include a bounded
list of addresses and carry the warning in the same page notes
returned to the download review and agent. Keep the last value
visible where the workbook already displays it. Do not recalculate
or confirm a number while drawing. Current and ordinary saved values
need no such warning.

Only visible cells in the printed panes count, including repeated
titles. Exclude hidden rows and columns, omitted sheets and ranges
outside the printed selection. Preserve any header and footer,
including on pages with tight margins. Keep page count, paper
size, print order, breaks and repeated headings. An unaffected page
must remain unchanged. Show existing missing-font diagnostics and
chart labels alongside the print settings.

Exercise existing page setup through a typed workbook and an
authorized service, review in the editor and save the actual PDF.
Verify text, positions and page boundaries with the independent
local PDF reader. Check the full workbook and a current range after
a stale edit, repeat exports, undo and redo, viewer permissions,
tenant isolation, and Office import and export. Keep native Excel
print comparison, measured performance and release evidence open.

A date or time code in a header or footer prints the moment of the
request, taken from the clock of the server or of the SDK host. The
server uses the time zone of the workspace, or UTC when it has none.
The text has the short form that a cell with the workbook's short
date or time format shows. Two exports at the same moment are equal.

## Evidence

Specification f25a8f3a7 preceded SDK failures f55111398 and service
failure 579d786a8. On a synthetic report the cached result in B2
was 20. After the input became 11 the SDK reported out_of_date.
Poppler read the old value without any explanation in the two-page
PDF. The PDF had no warning to review. The same failure was observed
for a repeated title printed again on page two.

The original local test revisions 025e96f5c and 81dd44100 are
preserved on the original print test branch. The first check also
revealed a reading-order assumption in the new fixture. Poppler
listed 20, 30, 40, 60 by column. The bounding boxes at y coordinates
68.4368 and 80.4368 place 20 next to 40, and 30 next to 60.
The corrected fixture sorts by y and then x before checking the
unchanged expected rows. A separate control with the two columns
reversed fails to match the original expectation. Both first failures
were repeated before restoring the product change.

At f593dbab0 the four SDK cases, eleven prior print tests and the
browser and real-service case passed. The browser changed worksheet
scale from 75% to 100%. The printed quantity grew by the expected
ratio. Review covered owner and viewer reads, a denied viewer write
and a denied outside tenant. Engine and server strict types and
targeted lint and formatting passed.

Independent extraction now reads a warning naming B2 under page one,
outside the existing footer. The independent PDF SHA-256 changed
from `67c16104e4eb91a157473c3545f3253b73cfdef58139043da8ad1084c92e29cd`
to `4801a729b757ac65409ddc8c460e6a887372aa0fe5003ea0f8e588c11d8ec7d3`.
The current report, the selected current range and landscape chart
remained byte-identical. The chart retained both category labels and
reported a substitution with Liberation Sans.

This covers ordinary cell results on the tested pages. The warning
lists up to three locations and reports additional affected cells
collectively. Pages with no suitable margin are reduced uniformly
to leave room for the measured warning band. Native Excel comparison,
linked chart and object parity, measured performance and the combined
release checks remain open.
