# SL-01 · Independent slide copies and stable order

The four slide lifecycle commands are CMD-DECK-ADD-SLIDE, CMD-DECK-DUPLICATE-SLIDE, CMD-DECK-MOVE-SLIDES and CMD-DECK-DELETE-SLIDES. Exercise D06 against the complete graph in the registered SL-01 specification.

Create a titled slide with speaker notes, a chart with an embedded workbook and a link to a second slide. Duplicate it. A chart, its workbook and speaker notes each belong to one slide. If a chart appears on the notes page, its mutable graph also needs an independent copy. The copied notes must point back to the duplicate. Keep shared resources such as layouts and notes masters shared. Follow the relationships in the saved PPTX, including embedded workbooks. Edit one copy, move it, remove a slide and undo. Slide identity and the surviving link target must stay stable throughout.

Use the browser to exercise creation, duplication, ordering, deletion and recovery. Compare the installed typed client, HTTP and MCP through discovery, retry, history, permissions, competing changes, restart, undo and redo. Keep native PowerPoint compatibility and performance qualification separate.
