# SH-50 · Quarter grouping, subtotal order and contributor identity

Starting at `3a3bd5f0`, `WorkbookSession.pivotRows` provides stable source sheet and row keys, but the editor shows only the current cell address and `fetch` with `what: "trace"` omits the stable key. Sorting by subtotal changes which member is at an address. Inserting source rows changes the addresses of existing contributors. Neither change should lose the identity of an original contributor.

Group dates into calendar quarters and put the largest subtotal first. Enable tracing the selected result in the editor without retyping its address. Show the corresponding source cells and stable row IDs and let the user jump to an input. For authorized agent reads, add an optional `pivotRow` on each direct contributor in `sources`. Use the stable whole-row place accepted by the existing read operation. Keep `id` reserved for source documents. Do not assign a row ID to the total itself, an ordinary calculation, or a formula's transitive inputs. A confidential note must stay out of the trace.

Exercise a quarter with two rows of 7 and 9, a lower subtotal of 5 in another quarter and an excluded row. Read the trace in one-step pages, resolve each row, then insert a larger sale in another team. Reject the old continuation, withhold stale drill results and refresh. Verify the original two IDs at their new source addresses and the new result position. Compare authorized typed SDK, HTTP and MCP observations. Preserve tenant boundaries, role filtering, limits, undo and redo. Record external qualification separately.

## Focused results

Three cases failed on `c6bb3de4`. The [browser assertion](evidence/sh-50-c6bb3de4-red.json) found no action for the selected result. The installed client and HTTP returned no identities for either the typed or calculated direct input. The runner classified both comparison failures with a custom message as Error, so the browser AssertionError supplies the registered first failure.

Revision `4d782207` adds the optional field to `fetch`, exposes it in `TraceStep` and preserves it through the Sheet trace cursor. `pivot-panel.tsx` traces the selected cell and shows each resolved source row beside its jump. The whole-row identifier can go directly into a content request. Existing document source IDs retain their meaning.

All 26 focused tests passed with 338 assertions, including the browser jump and an insertion moving both source and result addresses. [57 measured comparisons](evidence/sh-50-4d782207-integration.json) matched across the installed client, HTTP and MCP. The [SH-49](evidence/sh-49-4d782207-integration.json) and [command](evidence/cmd-spreadsheet-set-pivot-4d782207-integration.json) comparisons were repeated against the new panel. Engine, browser and server strict types, focused lint and formatting passed.

SH-50 remains partial. Native grouped XLSX, performance and combined verification remain open. The shared action contract and affected shared claims require coordination before the combined gates.
