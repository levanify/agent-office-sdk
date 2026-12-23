# SH-08, SH-10, SH-11, SH-13, SH-14, SH-26, SH-28 and SH-30 · Behaviour completed for version 1

The [audit](v1-sheet-audit.md) says what was missing. Each part below names the rule that the first failing test states.

## SH-08 · Direction of a series

A series that goes on from a single cell counts away from it in the direction of the fill. Down and right add one. Up and left take one away, for numbers, dates, months, weekdays, quarters and numbered names. Two or more seeds keep their own step in either direction. A date crosses a month end by the calendar.

## SH-10 · Whole characters

`setTextStyle` begins and ends between two characters as a reader sees them. A letter with a combining accent, a family of joined emoji, an emoji with a skin tone and a flag are each one character. A range that begins or ends inside one is refused as `invalid`, and the cell stays as it was.

## SH-11 and SH-13 · Alignment and text direction in the cell inspection

`fetch` with `object` at `Sheet1!@formats:B2` answers with the whole look of a cell. Add `alignment` to it, with the words that `setStyle` takes: `across`, `down`, `wrap`, `shrink`, `indent` and `turn`. An agent can then read back what it set. The other fields stay as they are.

Excel holds an angle of 0 to 180, or 255 for stacked letters. Refuse 181 to 254, because Excel repairs a file that has one.

## SH-14 · A picture inside a cell

`addPicture` with `inCell: true` puts the picture into the cell at `at`, as its content. It then belongs to the cell. It sorts, moves, copies, fills and clears with the cell, and it fits into the cell however wide or high that is. A picture without `inCell` keeps floating over the sheet and stays where it is when rows are sorted.

- Refuse `inCell` together with `replace`, `name`, `width` or `height`. Refuse a cell that is locked, covered, part of an array or part of a pivot, as for any other content.
- Reading the cell answers with `picture`, which holds its description. A formula that reads the cell gets `#VALUE!`. Excel can also show the picture through a formula such as `=B2` or a lookup. That is left out.
- XLSX uses the form of Excel: an error cell with a rich value of the kind `_localImage`, and the picture under `xl/media`. A file from Excel with such cells opens with its pictures, and an edited copy keeps them.
- The grid, the printed page and the picture of a sheet for an agent draw it inside the cell, in proportion.
- A person chooses a picture with **Add picture in cell** beside **Add picture**.
- XLS, XLSB, ODS, CSV and TSV cannot hold a picture inside a cell. The export writes `#VALUE!` there and says so in its notes.

## SH-26 · Duplicate keys that are calculated, and longer lists

A key may be a formula or part of a spilled result. Compare its confirmed result with the same types as a typed key, so 2 and "2" stay apart. When a key is missing or may be old, refuse and ask for a calculation, and remove nothing. Accept up to 100,000 rows with at most 500,000 key cells. The preview, the edit and the dialog use the same rule.

A picture inside a key cell is compared by its file. Rows with different pictures are never duplicates of each other, although a formula reads `#VALUE!` from both. A copy of the same picture is a duplicate.

## SH-28 · Clean spaces in place

`clearCells` with `what: "spaces"` gives each typed text in the range what `TRIM` gives: no space at either end, and one space where several stood together. Only the ordinary space is touched. Non-breaking spaces, tabs and line breaks stay, and so do numbers, formulas and their results, notes, links and formats. Styled parts of a text keep their style. A text of nothing but spaces becomes an empty cell. Protected cells, other permission rules, simultaneous edits, retry and undo work as for any other change to a cell. The Data menu offers it as **Clean up spaces**.

## SH-30 · Columns of formulas

A table column goes on with its formula. Look at the five data rows nearest to a new row. When more than half of them hold the same formula, relative to its row, none of them is blank and none holds another formula, the new row receives that formula. This holds for a row that is added by typing below the table and for a row inserted into it, however the formulas came there: typed, filled, copied, or present before the table was made. A value typed over one of the formulas is kept and does not end the column. A column that an imported file already declares keeps working as it does. Undo takes the filled cells away with the change that caused them. XLSX states the formula as `calculatedColumnFormula` when the whole column follows the same rule.

## Acceptance

Run the acceptance scenario of each ID on the public workbook session, then through the installed client, HTTP and MCP with an editor, a viewer and another organisation. Compare refusals, a stale revision, a change beside another writer, a repeated request, undo, redo and an XLSX copy. Use the real editor for the control that a person presses. Keep native Excel, performance and the full check separate.
