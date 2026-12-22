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
