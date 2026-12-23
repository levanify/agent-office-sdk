# C04, C09 and GATE-527 · historical document and deck displays

Replay the protected 2026-12-19 histories with the current engines. The SDK reader must allow an explicit `historyDisplay: '2026-12-19'` on a document or deck read. Select it by the date of the stored history, never by inspecting a digest, edit name or file contents. Use the same file, role filtering, pagination, marks, chart data, calculations, text, comments and undo path as ordinary reads. No new wire version, history conversion, change to Office bytes or owner decision follows from this option.

For the dated display, render heading addresses, IDs and titles without the later hierarchy fields. Use the revision's own text for a tracked formatting change. Show the original bridge mismatch including label, supplied value and computed total. Leave out the later cluster gap and overlap note. Generate chart prose before shortening an outline or composing content. Keep all four enrichments on ordinary reads. User text that resembles generated prose stays literal.

Compare every opening, replay and undo with the original fingerprints. A changed starting result, edited result or unreadable record must still fail. In parallel verify that ordinary reads keep the new details and return to their initial state on undo. Current histories must continue using the full current display. This case covers a dated SDK history comparison only. Keep other gate requirements and all human review items open.

## Reproduction and scope

At `b0078251`, `bun run contract` exited 1 with 59 broken histories and 300 review items. The prior history came from `0da88cdd26b20c28456ff8512c3a0618c5bd600b`. Its unchanged [history file](../../packages/checks/contract/2026-12-19-histories.json) has SHA-256 `c051a50bdd20b5a4d15138cd4dbda3ce7cb262543e58360e50e88e9e1e90da9e`.

The original comparison stops at the first mismatch within each edit. To inspect every stage independently, load each public engine from the original revision and from the V1 baseline. Decode each starting file, then read outline, content and comments as owner with no place or cursor and limit 1,000,000. Repeat immediately after replay and after undo. Materialize document text and omit marks exactly as the [history recorder](../../packages/checks/src/contracts/histories.ts) does. Compare the complete JSON for each step in file order. This checks 57 document and 76 deck entries at three stages apiece.

| Difference at the V1 baseline | Observed impact |
| --- | --- |
| Heading hierarchy | 674 depth and 168 parent additions across 56 document histories. |
| Formatting revision | Opening and undo of document reviewChanges included the excerpt “Bold now”. |
| Cluster settings | Document and deck setChartStyle appended a gap of 60% and overlap of −5%. The document outline also included a shortened version. |
| Bridge explanation | Document and deck setFinanceParts added the row and advice. Both still reported 30 against 28. The shortened document outline changed too. |

Across the documents, 57 opening, 56 replay and 57 undo displays differed. The two deck differences occurred after replay. The heading and chart differences overlap. Existing history files and their recorded edits require no rewrite.

## Focused results

The initial failures are in `c19468c7` and `76da7bca`. At `2cc585ca` all five strengthened cases failed before implementation, including [a direct chart object](evidence/gate-527-chart-2cc585ca-red.json) and [a paged session read](evidence/gate-527-session-2cc585ca-red.json). The SDK and history replay change is `5af2e59e`. Call `session.read({ what: 'outline', historyDisplay: '2026-12-19' })` for the recorded presentation. The selection lasts for that read only.

At the product revision, `bun run contract` reported zero breaks across 13 actions, 181 edits and 188 kinds of recorded step. All 300 review lines matched the prior report byte for byte. The history comparison exercised 108 spreadsheet, 76 deck and 57 document entries. These are recorded examples, separate from the original capability inventory.

Run `bun run test --workers=1` with the five suites in `packages/checks/src/contracts/` named `session-display`, `history-display`, `histories`, `every-edit-saved` and `command-replay` with the `.test.ts` suffix. All 36 cases passed with 135 assertions, including current histories and internal Office package round trips. The dated cases exercised reads, saved bytes, literal content, undo and deliberate mismatches. Focused lint passed.

At `5af2e59e` all 399 dated observations matched the original engine byte for byte, and all 399 ordinary observations matched `b0078251` byte for byte. This comparison covers the serialized display described above. Engine, browser and server strict types passed. All 14 changed source and test files passed formatting. The structural audit accepted 1,492 specifications with zero errors and retained all 1,492 holds without a full run.

GATE-527 remains partial. This work supplies no installed client, HTTP or MCP compatibility proof, native trial, performance qualification or owner approval. The full combined run belongs to integration. The other listed surfaces, including permissions, isolation, retry and concurrency, remain open in the ledger. Keep the 300 review items for human assessment.

## Spreadsheets on the dated display

The 108 spreadsheet histories need the same option. `readSheet` accepts `historyDisplay: '2026-12-19'`, and the comparison passes it for spreadsheets as it does for the other two kinds. A dated cell holds only the seven fields that the protected contract names: `state`, `value`, `shown`, `lastKnown`, `asOf`, `error` and `formula`. This is a list of what may be shown, so a field added to cells tomorrow cannot change a recorded display either. A dated outline entry holds `place`, `id` and `title`. Its title leaves out the text inside a shape and the later chart notes. A function that is not portable stays hidden, because that is a rule about access.

Ordinary reads keep every later field. The rows, places, marks, page size, cursor, role, file bytes, calculation, replay and undo are the same on both displays. Nothing recorded is written again.

The cause is `fixedArray`, which `7b62edbb` added to each member of an array formula with fixed bounds. The sample workbook holds two such cells. Read with that one field left out, all 108 openings and all 108 replays gave the recorded fingerprints, so no value, formula, format or place had changed.
