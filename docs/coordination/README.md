# Parallel integration

Follow the [integration cycle](cycle.md) at every handoff. Only active workstreams participate in a round.

Main coordinates local development from 4a7d7bcc. The [baseline](baseline.json) identifies the exact inputs. The original CSV matches the supplied 406 rows byte for byte. Plan line 48 points to the checked-in release record. Other differences are trailing whitespace. The separate chart plan's Appendix C and G content is included in the frozen plan. No baseline rating implies live verification.

The [registry](owners.json) assigns exactly one primary and named contributors per ID. M04 requires an exact match against the original capability rows and expanded specification IDs. Refuse omissions, unknown or duplicate IDs, invalid owners and repeated contributors, including self-contribution. Keep the two inventories separate. New scope enters the registry before product work. A contributor cannot mark another owner's item complete.

| Session and instructions | Branch | Sibling suffix | First unit | Integration dependency |
| --- | --- | --- | --- | --- |
| [Sheets](prompts/sheets.md) | codex/sheets-calculation | sheets | FN-COMBIN and FN-COMBINA | Charts supplies the chart model. Platform supplies transport support. |
| [Charts and Decks](prompts/charts.md) | codex/charts-decks | charts | TC03 | Main owns shared drawing, OOXML and binding contracts. |
| [Office companions](prompts/addins.md) | codex/office-addins | addins | XL01 | Sheets supplies workbook data. Charts supplies chart definitions. Main serializes real Office tests. |
| [Documents and PDF](prompts/documents.md) | codex/documents-pdf | documents | DO-01 | Main supplies shared fonts, drawing and package registration. |
| [Boards and tables](prompts/boards.md) | codex/boards-tables | boards | BO-01 and RT-01 | Main supplies core and registration. Platform supplies persistence and transport. |
| [Platform and agents](prompts/platform.md) | codex/platform-agents | platform | WORK-K1 and CHAT | Engines own domain operations. Main reviews shared contracts, authorization and migrations. |

K12 and K21 require board, table and pdf to be pure artifact engines at the same level as sheet, doc and deck. They cannot import peer engines or browser APIs. The office-addins package consumes public product interfaces. Its model is pure and its host adapter and UI run in the browser. Global rules, package entry points, type coverage and lockfile changes belong to main. No new distribution is implied.

Store each workstream's specification and machine-readable evidence under its own units directory. Keep red commits in the branch history. Main reviews individual units and merges verified commits without squashing, regenerates shared registries and history, then reruns affected surfaces. Preserve previously pinned evidence unless the same behavior is freshly demonstrated. Synchronize a clean branch only with its owner's knowledge. Never move a checked-out branch under an active editor.

The local session map, database assignments and latest detailed logs stay in ignored coordination directories. Each checkout has separate dependencies, credentials, scratch, caches and generated output. Use one focused worker per checkout. Serialize full checks, measurements and native application operations. The integrated SHA must match its test, package and release reports. Keep incomplete work on hold.

## Shared workstation

Use `OFFICE_CHECK_SERIAL=1 pnpm check` where simultaneous compilers, lint and tests would compete with other worktrees. The same flag serializes all three type projects and restricts the test runner to one worker. Failures remain fatal. Keep the per-worktree database and temp directory settings. The [dashboard](dashboard.md) distinguishes local submissions and central integration.
