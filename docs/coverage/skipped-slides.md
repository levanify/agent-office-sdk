# SL-07 · Skipped slides and direct navigation

Normal presentation playback, its slide list, editor selection, template inspector, slide outline, presentation comparison and default print selection must agree on slide visibility. An omitted show flag means visible. Interpret the imported false values 0, false and off consistently and keep 1, true and on visible. The explicit print option includes hidden slides. Hidden slides remain directly navigable by number or stable identity for authorized readers. Existing approval controls still govern presenter sessions.

Verify that a second editor can hide a slide during a normal slide show, skip it when advancing and reveal it again when the flag is restored. Observe exported files before and after a change, preserve the original representation on undo, and confirm stable IDs after reordering. Compare typed SDK, HTTP and MCP discovery, inspection, conflicts, authorization, retries, restart and a reversible edit. Keep native PowerPoint validation separate from this local evidence.

## Focused results

At `38ec0a29` the first outline check included a whole-deck summary in its list of slides. The corrected [slide-only case](evidence/sl-07-67617829-flags-red.json) and the [editor case](evidence/sl-07-67617829-browser-red.json) at `67617829` reproduced the same defect. A slide marked `show="false"` disappeared from default printing but still appeared as visible in the outline and thumbnail strip. The [undo case](evidence/sl-07-b9cb0ff2-history-red.json) at `b9cb0ff2` restored the exact imported `show="off"` after a reorder but still reported it as visible.

Revision `4f533b34` uses one interpretation of the native flag throughout inspection, playback, printing and comparison. Undo preserves the imported representation. Editor commands retain their routing with their handlers and availability rules in separate modules. All three reproductions passed. The browser case advanced past a skipped slide, responded to a live visibility change, restored the newly visible slide, and verified reveal, undo, redo and reload.

At `5defe60d`, 75 focused tests across 18 files passed with 1,886 assertions. Engine, browser and server types, lint and formatting passed. The [integration record](evidence/sl-07-5defe60d-integration.json) links 66 [observations](evidence/sl-07-5defe60d-observations.json) from the installed SDK, HTTP and MCP. The same run repeated the SL-02, SL-03 and SL-04 comparisons for shared editor changes. Native PowerPoint, performance and combined qualification remain open.
