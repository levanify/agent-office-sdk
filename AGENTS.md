# How to work in this repository

Agents write and maintain this code. The structure, the types and the checks stop mistakes. When a check stops you, read its message: it names the fix.

## Start

During [continuous V1 implementation](docs/coordination/cycle.md#continuous-implementation-for-v1), follow the owner’s 22 December schedule. Apply focused behavioral and regression tests, strict affected type checks, lint, formatting, review and evidence to every change. All 406 roadmap features are active. Hold new full runs until all in-scope functionality is implemented and combined on local main. This overrides the timing of the full checks below for this phase only. Keep the complete verification requirements and repeat failed checks after repairs.

Use Bun 1.5.0. Run focused suites with `bun run test packages/core` or the path to the relevant test. Use the repository runner for discovery, isolation, concurrency limits and verification of the full test inventory. Set `OFFICE_CHECK_SERIAL=1` on memory-constrained hosts.

```bash
bun install --frozen-lockfile
bun run check
```

`bun run check` runs strict Bun type checks, the repository rules, Bun lint, the independent Oxlint diagnostic check, Bun formatting, the tests and the evidence gates. Run it after every change. `bun --no-env-file --no-install packages/checks/run/types.mjs engine` and `bun --no-env-file --no-install packages/checks/run/lint.mjs packages/sheet/src/file` check one part. Use `bun run check:format` before committing. Write changed JS and TS sources with `bun run format`. Full history is required.

## Where things go

The map is `packages/checks/lint/places.mjs`. A path says what a file is, where it runs and what it may use. A file that fits no line is refused.

| Package | Owns |
| --- | --- |
| `core` | IDs, edits, changes, undo, the conflict rule, the 13 actions, live messages. Knows no file type |
| `ooxml` | Office packages and XML. Everything written goes through elements |
| `draw` | Fonts, text, shapes, charts, painters, comments, links and sources |
| `sheet`, `deck`, `doc` | One file type each. They never import each other |
| `server` | Database, access, history, live editing, HTTP and MCP |
| `react` | The panel beside the chat |
| `checks` | Lint rules, checks against real files |
| `app`, `plugin` | Our own app, and the Claude plugin |

Inside a file type: `model/` is the file in memory, `edits/<subject>/` one file per edit, `file/` Office files, `layout/` drawing instructions, `read/` what an agent sees, `editor/` React. Only `public.ts` is visible to other packages.

## Rules that the checks enforce

- No comments. A name, a type or a case says it. Reasons belong in a case.
- No `any`, `as`, `!`, or comments that silence a check. An exception goes in `exceptions.json` with a reason and an end date, and the owner approves it.
- No `useEffect` and no hand-written `useMemo`. The page is touched only in `hooks/`.
- Engines use no clock, random number, network, file or page. What they need is handed to them.
- Nothing at the top of a file may change. State belongs to the open file.
- One file holds one edit, one action or one Excel function, and is named after it.
- A file has at most 400 lines. A table of data goes in a `.data.ts` file.
- Names say what is inside: no `utils`, `helpers`, `types`, `common`.
- A refusal is a result (`refuse('deleted', '...')`). An exception means a bug.
- Every test name begins with the line of [docs/capabilities.md](docs/capabilities.md) that it proves.

## How an edit works

`resolve` turns addresses into permanent IDs. `check` holds every reason to refuse. `touches` says what it changes or relies on. `apply` changes the file, cannot refuse, and returns its undo. A copy of the smallest one is the best start.

## When something was wrong

1. Write the test that fails.
2. Fix the cause where it first goes wrong.
3. Run `bun run check`.
4. If the same kind of mistake happened before, make it impossible: structure first, then types, then a lint rule, then a test.

## More

[docs/README.md](docs/README.md) is the map of the plan. [docs/status.md](docs/status.md) says what exists and what does not work yet. [docs/known-gaps.md](docs/known-gaps.md) lists ways past the checks.

## Expanded capabilities

Read [the expanded standard](docs/coverage/standard.md) before adding behavior. Keep specifications, failing cases, product work and proof in separate changes. Every new behavioral case carries its existing capability prefix and a registered marker such as `[cap:SH-42]`. Check the full execution report with `bun run check`. An open row blocks release. Existing Office, owner and protected reference decisions still apply.

## Regression enforcement

| Rule | Enforced by |
| --- | --- |
| Keep the 241 original IDs and the historical 210 and 196 split while activating the full roadmap. | [V1 scope](docs/coverage/v1.md), `expanded/v1.ts`, `v1-scope.test.ts` |
| A case builder needs a current registered value import. Orphaned, changed and runnable modules stay visible. | `runtime/discovery.ts`, `registered-builders.test.ts`, `fixture-collection.test.ts` |
| Verify each first failure against an actual prior specification, an isolated test commit and subsequent implementation. | `expanded/history.ts`, `history-proof.test.ts` |
| Preserve each accepted red receipt even when another case proves the same ID. | `expanded/proof.ts`, `first-failures.json`, `retained-failures.test.ts` |
| Check each reviewed fixture against both Git revisions. Keep all repeated assertions, exclude aborted setups and verify the exact later URL assertions. | `reviewed-runs.data.ts`, `history.ts`, `draft-history.test.ts`, `focus-amendment.test.ts`, `permission-history.test.ts` |
| Publish session tools and their input and response fields only for installed providers. | `sessionFor`, `installed-selections.test.ts`, `pdf-tools.test.ts`, `document-tools.test.ts` |
| Reserve native drawing numbers from the entire imported slide and each newly created group member. | `shapeNumbers`, `imported-numbers.test.ts`, `timeline-authors.test.ts` |
| Use the same command in every workstream and run the compiler printed in the embedding guide. | [Shared workstation](docs/coordination/README.md#shared-workstation), `runtime-ci.test.ts` |
| Keep strict compiler diagnostics and lint coverage across the runtime migration. Every failed stage must fail the check. | `native-diagnostics.test.ts`, `runtime-environment.test.ts`, `resource-limits.test.ts` |
| Reject an invalid archive guide before installation. Launch an editor browser only for a page request. | `archive-launcher.test.ts`, `editor-launch.test.ts`, `at-rest.test.ts` |
| Compare generated Office identities by use and relationship binding. Keep literal document text. | `comparableParts`, `relationship-identity.test.ts`, `table-identity.test.ts` |
| Compare linked values in the displayed chart and statement separately from transport metadata. | `judgeUpdatedLinks`, `linked-values.test.ts`, H03 in Documents and Decks |
| One Office task pane browser at a time, while independent suites may overlap. | `runtime/execute.ts`, `runtime-schedule.test.ts` |
| Keep deployed private worker entries and dependencies in the archive while exposing only public exports. | `officeRuntime` in the server manifest, `keepWhatIsReached`, `worker-archive.test.ts` |
| Validate the real Compose isolation mode against the app settings boundary. | `readSettings`, `worker-settings.test.ts`, `isolated-workers.test.ts` |
| Drain every startup failure before testing transaction cuts. Advance only the test server clock across rate windows. | `interruption-order.test.ts`, `rate-clock.test.ts`, `forty-files.test.ts` |

Run `bun run check` on a clean revision. Keep prior handoffs as historical evidence. Add fresh links without overwriting a prior run or changing protected references.
