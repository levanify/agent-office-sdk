# DO-44 · Footnotes in sections

Add a note before another. Inline references and printed notes follow the
order of visible body references. Retain each note's identity through a move,
an earlier insertion, a deletion and undo. The address “footnote 1” is an
ordinal even if the first printed marker is IV. A long footnote can continue
over a section boundary without losing, duplicating or covering text.

In setSection the optional footnoteNumbers holds format (decimal, upperRoman,
lowerRoman, upperLetter or lowerLetter), start (1–3999) and restart
(continuous or eachSect). Apply to one section or all. Null clears these
section overrides and preserves unrelated note placement. Read document
defaults and then section overrides. Number a section that restarts from its
own starting value. For a continuous section keep the running counter, using
its own format. Suppress automatic custom marks. Keep page-dependent imported
restarts visible as an unresolved limitation.

Check marked words, native Word section properties, page assignment,
reopening, invalid inputs and atomic rollback. Compare the author, reader
and unrelated tenant through the installed client, HTTP and MCP. Preserve
the original dated replies. Expose the same numbering choices to editors
and inspect displayed labels independently of ordinal addresses. Native
Word and performance remain independent gates.

## Mark formatting

A footnote mark appears as a superscript in the paragraph. Object replies must
validate the existing document run fields raised (super or sub), strike
(boolean) and highlight (a colour string), without making these required for
ordinary runs. Reject incorrect types and spreadsheet-only script names.

## Focused evidence

On 944f6d813441de38c61d4e7bda506e9520f94dc0 the first section printed
A and B instead of IV and V. The second section's format was being used
throughout the file. Setting the two section rules also failed. The same
import, edit, page, export and undo assertions now pass with one counter
shared by body marks, note bodies and supported NOTEREF references.

On a75fa82c the footnote object lacked its source location and printed
label. On 26bff7fc reading the paragraph with the raised mark caused a
server contract failure. The editor case also used an incomplete accessible
name for the menu item and now matches its shortcut. On 7f952cd6 the
validator accepted the unrelated spreadsheet script spelling. The current
paragraph schema accepts only super and sub while leaving ordinary
paragraphs unchanged.

On a0748f576499e115a2ed321909f4cdea75b4cbbb, 119 tests in 13 files passed
with 1,145 assertions. All 39 installed-client, HTTP and MCP observations
matched. Browser checks cover adding a footnote, changing its printed
number and format, reopening, editing the body, deleting and undoing.
A separate test checks every line of a 75-line note continuing across a
section boundary and its stable identity after a preceding insertion.
Page-specific restart fidelity, native trials, performance and the combined
checks remain open. Shared document source bindings require revalidation
after the endnote work.
