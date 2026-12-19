# checks

Our own lint rules, and checks that look at the real thing.

- `lint/` the map of folders and the rules, each with examples that it must refuse and accept
- `run/check.mjs` everything that has to pass
- `run/drive.mjs` starts the whole product with files and a database of its own, and uses it in Chrome. `--help` lists the steps
- `run/files.mjs` the checks against real Office files, which are not in the repository
- `run/capabilities.mjs` says which promised capabilities no test names, and fails when no test starts with a number of `docs/known-gaps.md`
- `run/sheet-editor-seen.mjs` looks at the pictures that Chrome really showed: each letter, what was painted over, and what was drawn twice
- `run/typed-like-chrome.mjs` types and deletes emoji, accents and composed words in each editor, and compares with a real text field
- `run/functions.mjs` compares every function with LibreOffice. With `--workbook calls.xlsx` it keeps the workbook. Open and save that in Excel, and give it back with `--answers calls.xlsx`
- `run/valid.mjs` asks Microsoft's validator, in a container without network
- `run/charts.mjs 5000 1` draws 5,000 random charts, beginning with number 1, and measures each against its own axes. It says the number of a chart that is wrong or does not end
- `run/contract.mjs` refuses a change that would break someone who uses our API
- `contract/` the published contract of each version

A limit can be lowered by anyone. Only the owner raises one.
