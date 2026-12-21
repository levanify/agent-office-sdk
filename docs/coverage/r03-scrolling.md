# R03 scrolling in the spreadsheet editor

GATE-530 covers UI speed. The scrolling case uses the existing 100,000-cell workbook with conditional formatting, data bars, frozen panes and twelve charts. Keep the existing browser judge, including its first picture, presentation count, machine load, frame loss and concurrent edit rules.

For an unchanged, unmerged sheet, vertical movement by one row with the same visible columns should read whole rows only for newly exposed content and any changed pane boundary. Count distinct rows requested through the sheet reader. An overlapping pane must still produce the same instructions as a fresh view. Keep work bounded by the visible area of each pane.

Preserve text overflow, fill ordering, joined borders, grid lines, clipped merges, frozen panes and the effect of an edit, resize or horizontal scroll. Compare the real grid canvas with the original at matching positions, including reverse movement and a remote edit. The deterministic work count supplements the browser run. It cannot replace timing evidence or qualify the full speed gate.
