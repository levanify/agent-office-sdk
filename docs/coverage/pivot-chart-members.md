# SH-56 Pivot chart member identity

A linked chart and its pivot share one result. A point in that result belongs to the row and column members, independent of the physical cells occupied by the current view. Sorting by subtotal, filtering or moving the pivot must keep point colors and custom labels on surviving members. Replacing a column member must not transfer its custom point marks to the new series in the same column.

Use setPivot and setSeries on a real workbook. Compare the chart's point marks against the plotted member names before and after each change, then after undo, redo and snapshot reopening. Keep independent charts' positional editing behavior and the explicit refusal to claim native pivot chart export. Validate the command and editor paths where available.
