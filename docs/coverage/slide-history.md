# SL-04 · Group movement in slide history

Move a group on the first slide with the keyboard. Switch slides, undo and redo after navigating again. The reopened PPTX must retain the group and both children, preserve child coordinates and move the group by exactly the requested distance. An unrelated slide must keep its contents.

Compare the installed typed action client, HTTP and MCP. Record one move and a retry. Undo it after an independent edit and redo by targeting the inverse change after restarting the server. The redo must not move an object twice, remove another slide's speaker note or change any identifier. When another editor moves the same group, requesting undo of the older movement must surface the conflict and preserve the other editor's position. Refuse attempts by a restricted reader and isolate unrelated organizations.

Treat this as verification of E08 and D08 behavior that is already present. Keep qualifying evidence separate from development checks. Record a new failing case before repairing any defect.

## Focused evidence

At `b540df82`, 25 tests in five files passed with 147 assertions, including the existing two-author, past-and-undo and independent work suites. Strict browser and server checks passed. A browser moved the group ten points and verified exported PPTX geometry after navigation, undo and redo. The installed client, HTTP and MCP produced 51 matching observations, including stable child identities, both denied roles, organization isolation, retries, restart and conflict review. The existing implementation passed the new cases on the first run. No correction or first-failure record was needed.

See [the integration record](evidence/sl-04-b540df82-integration.json) and [the observations](evidence/sl-04-b540df82-observations.json). Native PowerPoint, timed checks and the integrated release gates remain separate.
