# SL-01 · Independent slide copies and stable order

The four slide lifecycle commands are CMD-DECK-ADD-SLIDE, CMD-DECK-DUPLICATE-SLIDE, CMD-DECK-MOVE-SLIDES and CMD-DECK-DELETE-SLIDES. Exercise D06 against the complete graph in the registered SL-01 specification.

Create a titled slide with speaker notes, a chart with an embedded workbook and a link to a second slide. Duplicate it. A chart, its workbook and speaker notes each belong to one slide. If a chart appears on the notes page, its mutable graph also needs an independent copy. The copied notes must point back to the duplicate. Keep shared resources such as layouts and notes masters shared. Follow the relationships in the saved PPTX, including embedded workbooks. Edit one copy, move it, remove a slide and undo. Slide identity and the surviving link target must stay stable throughout.

Use the browser to exercise creation, duplication, ordering, deletion and recovery. Compare the installed typed client, HTTP and MCP through discovery, retry, history, permissions, competing changes, restart, undo and redo. Keep native PowerPoint compatibility and performance qualification separate.

## Focused results

The [failing saved file case](evidence/sl-01-8e42389c-red.json) at `8e42389c` followed two distinct notes pages to the same editable chart. The original copy operation only rewrote the backlink to the slide. Commit `6c82e372` brings the notes page's internal targets through the same copy traversal as the slide. The stored result has independent chart and workbook parts with matching values and one shared notes master.

At `6b4a0bdd`, six focused files passed 40 tests with 322 assertions. The full package test checked both slide charts and the embedded worksheet values after editing one copy, reordering, deletion and undo. The editor test followed the saved notes through all four commands and recovery, then reloaded. [All 111 observations](evidence/sl-01-6b4a0bdd-integration.json) matched across the offline installed client, HTTP and MCP, including access to private notes, retry, restart and stale changes. Focused lint, formatting and strict engine and server types passed.

The scope is same-deck slide ownership. Existing rules on cross-deck access and comments remain in force. Native PowerPoint save and reopen, performance and the combined release checks remain open.
