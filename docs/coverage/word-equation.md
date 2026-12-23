# DO-43 · Editable Word equations

A paragraph can contain multiple inline equations. A display equation occupies
one otherwise empty paragraph. Insert at a zero-based UTF-16 offset, defaulting
to the end. On a subsequent paragraph object read, expose the offset, one-based
index, expression and math style. Replace by index, retaining the existing style
unless specified. Remove by index and null expression. Keep older history reads
unchanged. Require normal editor grants, revision checks, replay and undo.

Support Unicode text, nested `\frac{a}{b}`, `\sqrt{x}`, indexed roots such as
`\sqrt[3]{x}` and grouped scripts `x_{i}^{2}`. Render fractions vertically, size
root signs to cover the argument and give scripts and root indices separate
baselines. Store editable Office Math elements. Reopen an exported Word package,
change the formula and compare native element structure and coordinates.
Unrecognized operators, invisible runs and unsupported structures in imported
files stay intact and unavailable for structured changes. Preserve the existing
plain text fallback warning where exact layout is unavailable.

Reject unsupported commands, unmatched delimiters, empty arguments, malformed
Unicode, excessive depth or length, absent targets, mixed offset and index, and
display equations mixed with normal text. A failed batch leaves the original
document unchanged. No mathematical expression runs code or resolves a link.

Exercise the editor, installed SDK, HTTP and MCP against independent expected
values. Keep native Word fidelity and performance evidence separate from the
synthetic package and browser checks.

## Focused evidence

The isolated engine test on 6ad38099b11deb31f3d82e221a193b6a8db9a589
refused the requested insertion. The same case now compares the equation
hierarchy, painted baselines and undo history after a DOCX round trip.
The editor fixture initially stopped at host startup because the declared edit
did not exist. With the engine registered on bac9caf8 it reached the Insert menu
and found zero Equation entries instead of one.

On 06d5b6fcb0b7d2b7cf90f26fff108b93caae34df, 102 tests in 18 files passed
with 675 assertions. All 348 client comparisons matched, including 36 for
equations. In the browser, the author can edit after reopening and undo a
removal. A second writer inserting ahead of a draft disables the stale update
and leaves the draft available to copy. Code sample checks also passed.

The document tool catalog passed T20 on bac9caf8. The separate Decks catalog
on this branch was 39,791 characters against the 38,000 limit. Check the
coordinator's shorter catalog on the combined build. The synthetic Word
package check does not establish native Word fidelity. Unsupported operator
styles and imported constructs still use the fallback. Font and spacing
differences, performance, host announcements, the combined build and release
checks remain open.
