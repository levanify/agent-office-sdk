import { basename } from 'node:path'
import { fileURLToPath } from 'node:url'
import { functionNames } from '../../sheet/src/calculator/function-list.ts'
import { explained, notOpened } from '../src/engines/public-workbooks.data.ts'
import { comparedWithExcel, sources, unexplained, workbooksIn } from '../src/engines/public-workbooks.ts'

// node packages/checks/run/functions-public.mjs [NAME ...]    (FOLDER=/another/folder/ for other workbooks)
// Works out the public workbooks in reference/ that Excel saved, and compares with the numbers in them. It ends with 1 when a difference has no explanation. These files are public, so it may print their formulas.
const here = fileURLToPath(new URL('../../../reference/', import.meta.url)), folders = process.env.FOLDER === undefined ? Object.values(sources).map((s) => here + s) : [process.env.FOLDER], wanted = process.argv.slice(2), known = new Set(functionNames()), count = new Map(), shown = [], wrong = []
let opened = 0
for (const path of (await Promise.all(folders.map(workbooksIn))).flat()) {
  const book = await comparedWithExcel(path)
  if (book === 'not by Excel') continue
  if ('why' in book) { if (!notOpened.has(basename(path))) wrong.push(`${path} cannot be opened: ${book.why}`); continue }
  opened++
  wrong.push(...unexplained(book, explained))
  for (const { functions, is, place, formula, excel, ours } of book.cells) {
    for (const f of functions) if (known.has(f) && (wanted.length === 0 || wanted.includes(f))) { const row = count.get(f) ?? { same: 0, different: 0, 'not worked out': 0 }; row[is]++; count.set(f, row) }
    if (is !== 'same' && functions.some((f) => wanted.includes(f))) shown.push(`${basename(path)} ${place} ${formula}: Excel ${excel}, ours ${ours}`)
  }
}
console.table(Object.fromEntries([...count].sort(([a], [b]) => a < b ? -1 : 1)))
for (const line of shown.slice(0, Number(process.env.SHOWN ?? 60))) console.log(line)
for (const line of wrong.slice(0, 60)) console.log(`PROBLEM  ${line}`)
console.log(`${opened} workbooks that Excel saved, ${wrong.length} differences without an explanation`)
process.exitCode = wrong.length === 0 && opened > 0 ? 0 : 1
