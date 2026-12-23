# SH-83 · Authorized workbook report runs

Expose a typed workbook report over the same action client used by the installed SDK, HTTP and MCP. A host supplies its authorized client and a caller-generated change ID. A report supplies an existing workbook, the source revision, a bounded list of named cell destinations and corresponding scalar inputs. It writes approved inputs and recalculates the existing report in one attributed edit. Text supplied as an input stays literal, including a leading equals sign. Formulas and output logic belong to the authorized workbook. Scripts cannot inject commands, alter protection, access other documents by recipe, provide executable code or override permissions.

Support private preview and an exact-revision apply. A preview creates an explicitly returned private draft against the requested input, with no main-file changes. The caller can inspect or close it with existing operations. The apply path commits as one change or refuses all edits. Return the prepared action only after inspecting current workbook capabilities and verifying the requested revision. Submission and retry use the same immutable request and change ID. Preserve approval and refusal replies. A single authorized undo restores the original values and dependent results.

Accept one through 64 distinct inputs and target cells. Reject malformed cells, ranges, unknown or duplicate names, duplicate destinations, omissions, non-finite numbers and text over 2,000 characters before sending any mutation. Use normal cell validation. Reject forbidden, revoked and stale edits atomically. The host may discard a prepared run before submission. Preserve existing worker limits and authorization. No background scheduling or general-purpose code execution is included.

Use a synthetic margin report with an existing formula, apply identical inputs in a browser host and a Bun 1.5 process, compare the draft, committed result, history, retry result, recalculation and one-step undo. Exercise an installed client, HTTP and MCP. Keep the original Node-specific reference visible beside the Bun-only migration. A shared job lifecycle provider remains a separate dependency.

## Run a report

Supply an authorized action client, the workbook ID and revision read from the server, and a new change ID beginning with the generation in the server reply. This example assumes an existing formula `=A1-B1` in C1.

```ts
const prepared = await workbooks.prepareReport(client, {
  id, revision, changeId, mode: 'preview',
  recipe: [
    { input: 'revenue', at: 'Sheet1!A1' },
    { input: 'cost', at: 'Sheet1!B1' },
  ],
  inputs: { revenue: 17, cost: 5 },
})
if (isRefusal(prepared)) return prepared
return prepared.send()
```

Preparation checks the current capability list and file revision. Discard a prepared action to stop before submission. Call `send()` again on that same prepared action to retry an interrupted request. The server checks the effective role and each destination, enforces ordinary approval rules and records the authenticated author. Read the returned draft using `fetch` with `what: 'content'`, the file ID, the draft ID and `place: 'Sheet1!A1:C1'`. Close it without applying any changes through `merge` with `close: true`, the file and draft IDs, `baseRevision` and a fresh change ID. To apply the inputs on the main workbook, prepare again with mode `apply`, a new change ID and the reviewed source revision. Review changes before retrying at a newer revision.

Names begin with a Latin letter followed by up to 63 letters, digits or underscores. Values are finite numbers, booleans, nulls to clear cells, or up to 2,000 UTF-16 code units of literal text. Each step names one worksheet cell. The host keeps the recipe. The server receives only ordinary cell writes with validation enabled and one recalculation in the same edit.

## Run a report in the editor

Formulas > Run a report opens a form that is built from the names of the workbook, so a report needs no script and nothing extra is stored. Every visible name for one cell without a formula is an input. Every visible name for one formula cell is a result. A name for more than one cell, a hidden name and a cell that a formula fills are left out. A workbook without such names says what to name.

Check results is a dry run. It calculates the results with the typed inputs and shows them beside the present results. It writes nothing, sends nothing and leaves the calculator as it was. When someone changes the workbook the checked results are marked as not checked. Run report writes only the changed inputs and calculates again as one change with one undo. The same rules as for typing apply: a number, a percentage or a date is read like in a cell, text stays text also when it starts with an equals sign, and an input rule that stops a value stops the report before anything is sent. One report changes 1 to 64 inputs. Only people who may change cells see it available.

The form remembers the value that each typed input started from. When someone else changes that cell while the form is open, also while checked results are shown, nothing runs until the person chooses the new value or their own. An input that no one typed keeps the newer value. An input whose cell became a formula, or whose name no longer means one cell, is named with the reason and can be left out. A run carries the revision that the form showed, so the server refuses it when the same cell was changed in between.

The form closes when the server has saved the run. A refused run leaves it open with every input and the reason. Without a connection Run report is off and the form says so. A run that was already sent when the connection dropped ends as saved or as refused after the connection returns.

A downloaded workbook keeps the names, so the report runs again after the file is uploaded or opened in Excel.

## Verification and limits

The synthetic report starts with 10 and 4, yielding 6. In Bun 1.5 and Chromium the preview computed 12 while the saved result stayed 6. Applying twice with the same request produced one attributed change and one undo restored 6. The browser case uses a test host with the public SDK. The default editor builds its report form from the names of the workbook, as described above. The client comparison exercises a delegated editor, a viewer, a commenter, read-only delegation, a foreign tenant, a revoked grant, a locked second destination and a concurrent revision. The browser session uses an isolated local database and a throwaway profile.

Preview creates a private server draft and consumes ordinary storage and request quotas. The host remains responsible for closing drafts. Existing workbook calculation limits apply. Background scheduling, durable job status, cancellation after submission and separate agent discovery of named recipes remain open. The roadmap requested a Node comparison. The project now requires Bun without a Node toolchain, so the original Node comparison remains unverified. No Office-native, release or combined-branch qualification is claimed here.

The first isolated SDK check at `1717a4db1` failed because `prepareReport` was undefined. Product revision `dcc5d93e` passed that case. At `2be456c6d` the installed action client, HTTP and MCP each produced 19 matched observations, including closing the preview and confirming the main revision did not change. Affected engine, server and browser types, lint and formatting passed. The focused inventory includes 32 passing cases and 416 assertions across the new tests and the existing session, local batch, write policy, transport and discovery suites. The 64-field case checks the limit with a leading equals sign kept literal and an exact 2,000-character value. The invalid-input case refuses 21 recipes without contacting the host.
