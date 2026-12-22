# SH-32 and SH-33 · Choosing dates and looking up a payment

The user and agent share an editable key and a dated payment schedule.
The test calendar uses the 1900 and 1904 epochs. The written formulas use
English function names and explicit numeric and date formats.

- SH-32 selects only the live IF branch. A circular branch goes out of date
  only while selected, then recalculates when the condition changes. The
  same day has distinct serials under the two epochs and the same formatted
  leap day. Rounding milliseconds over midnight must advance the date.
- SH-33 exact VLOOKUP, INDEX with MATCH and forward XLOOKUP choose the first
  duplicate. Reverse XLOOKUP chooses the last. A larger unmatched numeric key
  selects the prior or next payment in explicit approximate modes. Replacing
  a duplicate key and changing a selected value must refresh large ranges.
  A missing key uses the explicit fallback, a failing lookup argument keeps
  its own error and a hit leaves a failing fallback unselected.
- A typed workbook exposes the functions and preserves typed formula caches
  through snapshot and XLSX. A stale change to a payment key is refused.
  Undo and redo recalculate both the date and payment.
- Chromium enters the formula and HTTP and MCP inspect the same workbook.
  A shared edit submitted twice applies once. A viewer cannot edit, another
  organization cannot inspect and an exported copy recalculates independently.

Use the retained calculation comparisons with their existing tolerances.
A passing extension of an existing case carries no new first-failure receipt.
Separate independent native replay, performance and integrated release review
remain required.

Focused verification at 003e9148 passed seven engine and SDK cases
(73 assertions), the isolated Chromium, HTTP and MCP case (21 assertions)
and 18 retained N05 comparisons for IF, DATE, TEXT, INDEX, MATCH, VLOOKUP
and XLOOKUP. The latter include both Excel and LibreOffice results. They
do not represent an Office application run on this new fixture. Strict
engine and server types, lint, formatting and both proof histories passed.
The 1904 setting belongs under calculation. When the circular branch is
active, the origin becomes out of date and the dependent strings are missing.
These fixture clarifications did not require a product correction.
