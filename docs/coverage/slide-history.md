# SL-04 · Group movement in slide history

Move a group on the first slide with the keyboard. Switch slides, undo and redo after navigating again. The reopened PPTX must retain the group and both children, preserve child coordinates and move the group by exactly the requested distance. An unrelated slide must keep its contents.

Compare the installed typed action client, HTTP and MCP. Record one move and a retry. Undo it after an independent edit and redo by targeting the inverse change after restarting the server. The redo must not move an object twice, remove another slide's speaker note or change any identifier. When another editor moves the same group, requesting undo of the older movement must surface the conflict and preserve the other editor's position. Refuse attempts by a restricted reader and isolate unrelated organizations.

Treat this as verification of E08 and D08 behavior that is already present. Keep qualifying evidence separate from development checks. Record a new failing case before repairing any defect.
