# sheet

Spreadsheets.

- `model/` is the workbook in memory. Rows and columns have permanent keys, so inserting one changes no formula
- `calculator/` reads formulas and works them out. `formulas/` has one file for each Excel function
- `edits/` one file for each edit
- `file/` Excel files and our own saved form
- `layout/` sizes, shown text and drawing instructions
- `read/` what an agent sees
- `editor/` the editor, a separate entry point

A result that we cannot calculate says so. It never looks like a current number.

## Use a workbook in a local app

Import `workbooks` from `@office/sheet`. Supply a host whose `context()` supplies the current author, time, fresh IDs and permitted data sources. Only open trusted internal snapshots with `workbooks.open`. Pass external Excel bytes to `workbooks.importOffice` and check the returned notes. For a workbook that Excel locked with a password, use `workbooks.openProtected` and `session.exportProtected` with `{ name, key, provider }`, where `key` is a handle of your choice and `provider` is `passwordEncryption({ crypto: globalThis.crypto, password })`. Your `password` function receives the name, the key and the purpose and returns the password, or `undefined` to refuse. Documents take the same. Inspect refusals with `isRefusal` from `@office/core`.

Use `session.edit` for an atomic array of `WorkbookEdit` commands. A range returned by `session.range('Sheet1!C1')` tracks its original target through row insertions. Resolve the address again to target the new occupant. Read results after the synchronous edit returns. Call the function returned by `session.onChange` when detaching a view, and call `session.dispose()` when closing the workbook. Undo history belongs to this session. Saved snapshots and Office exports do not contain that history.

The repository example in `packaging/workbook` shows the same calculation in Bun, a web page and React. Run `bun --no-env-file --no-install packaging/workbook-consumer.mjs` after building the archives. The trial installs only the core, OOXML, drawing and spreadsheet archives in a temporary project. It requires Chrome and the guide's dependencies in the local bun run cache.
