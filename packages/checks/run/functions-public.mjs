import { existsSync, readFileSync, readdirSync } from 'node:fs'
import { pathToFileURL } from 'node:url'
import { startCalculating } from '../../sheet/src/calculator/calculate.ts'
import { functionNames } from '../../sheet/src/calculator/function-list.ts'
import { writeFormula } from '../../sheet/src/calculator/formula-text.ts'
import { tokensOf } from '../../sheet/src/calculator/formula-tree.ts'
import { readWorkbook } from '../../sheet/src/file/read-workbook.ts'

// node packages/checks/run/functions-public.mjs [NAME ...]    (FOLDER=/another/folder/ for other workbooks)
// Works out the public workbooks of Apache POI in reference/ and compares with what Excel saved in them. These files are public, so it may print their formulas.
const folder = process.env.FOLDER === undefined ? new URL('../../../reference/apache-poi/test-data/spreadsheet/', import.meta.url) : pathToFileURL(process.env.FOLDER), wanted = process.argv.slice(2), count = new Map(), shown = []
if (!existsSync(folder)) { console.log('The Apache POI files are not here'); process.exit(0) }
const plain = (value) => typeof value === 'object' && value !== null ? value.error : value, known = new Set(functionNames())
const near = (a, b) => a === b || a === null && (b === 0 || b === '') || typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= 1e-12 * Math.max(Math.abs(a), Math.abs(b))
let opened = 0, refused = 0
for (const name of readdirSync(folder).filter((f) => /\.xls[xm]$/.test(f))) {
  let book
  try { ({ book } = readWorkbook(readFileSync(new URL(name, folder)), { title: name, zone: 'UTC' })) } catch { refused++; continue }
  if (book === undefined) { refused++; continue }
  opened++
  const saved = new Map()
  for (const sheet of book.sheets) for (const [row, cells] of sheet.filledRows) for (const [column, cell] of cells) if (cell.result !== undefined) saved.set(`${sheet.id}/${row}/${column}`, cell.result)
  const { workings: { cells } } = startCalculating(book)
  for (const node of cells.all) {
    const cell = cells.cellOf(node), excel = saved.get(node.name)
    if (!node.calculates || cell?.formula === undefined || excel === undefined || excel.state === 'missing') continue
    let names
    try { names = new Set(tokensOf(cell.formula).flatMap((t) => t.kind === 'word' && t.called ? [t.text.toUpperCase().replace(/^_XLFN\.(_XLWS\.)?/, '')] : [])) } catch { continue }
    const kind = node.state !== 'calculated' ? 'not worked out' : near(plain(node.value), plain(excel.value)) ? 'same' : 'different'
    for (const f of names) if (known.has(f) && (wanted.length === 0 || wanted.includes(f))) { const row = count.get(f) ?? { same: 0, different: 0, 'not worked out': 0 }; row[kind]++; count.set(f, row) }
    if (kind !== 'same' && [...names].every((f) => known.has(f)) && [...names].some((f) => wanted.includes(f))) shown.push(`${name} ${node.name} ${writeFormula(cell.formula, { book, sheet: book.sheets[node.at.sheet], row: node.at.row, column: node.at.column })}  we ${kind === 'different' ? plain(node.value) : kind}  Excel ${plain(excel.value)}`)
  }
}
console.table(Object.fromEntries([...count].sort(([a], [b]) => a < b ? -1 : 1)))
for (const line of shown.slice(0, Number(process.env.SHOWN ?? 60))) console.log(line)
console.log(`${opened} workbooks opened, ${refused} cannot be read`)
