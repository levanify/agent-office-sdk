# DO-28 · Binding and borders for a printed section

A person in Page settings or an agent using setSection (CMD-DOCUMENT-SET-SECTION)
can reserve binding space without changing an authored margin and frame any
combination of page edges. Read the resulting section in the document outline.
The SDK, HTTP, MCP and editor share this edit. It requires write access to
the document in its organisation. Read access allows inspection only.

* Target one section or all. Set gutter in points (0 through 1584), rounded to
  twentieths. Zero removes the allowance. gutterSide selects left or right on
  the first physical page. The document-wide mirror setting swaps effective
  margins including the gutter on even physical pages, including after
  restarting page numbers. A margin edit never absorbs the gutter.
* border takes an edge (top, left, bottom, right or all), a line (solid,
  double, dotted or dashed, 0.25 to 12 points, fixed or theme colour),
  and optional space in whole points (0 through 31, default 0). A line of
  "none" removes the selected edges. Optional offsetFrom sets the frame
  reference for the section to page or text. Keep the existing reference
  when omitted, defaulting to text. Other edges retain their own styles.
  Use a single edit batch for different styles on several edges.
* Refuse invalid enum values, unknown properties, nonfinite or out-of-range
  measures and layouts with no room for text. Check every target before
  applying. Preserve unaddressed section data, document content and history
  on refusal. Repeated assignments converge. Existing section conflict,
  request retry and grouped undo/redo rules apply to the whole edit.
* On save and reopen preserve w:pgMar/@w:gutter, w:rtlGutter and
  [w:pgBorders](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.pageborders?view=openxml-3.0.1)
  with top, left, bottom and right in schema order. Widths round to eighths
  of a point. Confirm physical origins in body and header, border paths,
  removal and inspection through DOCX and internal snapshots. Top binding,
  art borders and first-page-only display are outside these controls.
* Work per section is bounded by four edges plus existing column checks.
  Keep the document performance budgets. Local round trips do not qualify
  native Word, cross-client parity or performance without separate evidence.

## DO-28-EXT · Page selection, stacking and line patterns

Use the same authenticated section operation and client access rules. A border
can apply to all pages of its section, only its first page or to later pages.
Count from the actual section start even when page numbers restart. A frame
may appear behind or in front of text. A change to one edge retains the frame
settings unless the edit explicitly replaces them. Report the settings and
line pattern in the outline and page panel. Reject unknown choices atomically.

Extend border.line.dash with triple, dashSmallGap, dotDash and dotDotDash.
Use three strokes for triple, with centre lines two widths apart. Retain the
existing distinct dotted, dashed, solid and double strokes. Use display
(allPages, firstPage, notFirstPage) and zOrder (front, back) on the shared
frame. Defaults are all pages and front. These controls extend the initial
per-edge scope above. Keep unsupported imported styles on untouched edges.
Compare the section XML, actual drawing order, visible page set, coordinates
and stroke pattern after incremental layout, undo, redo and reopen. Verify
agent reads and permissions independently. Keep the existing binding, column,
page performance and native Word gates.

The serialization follows Microsoft's [page display](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.pageborderdisplayvalues?view=openxml-3.0.1),
[stacking](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.pageborderzordervalues?view=openxml-3.0.1)
and [line styles](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.bordervalues?view=openxml-3.0.1).
