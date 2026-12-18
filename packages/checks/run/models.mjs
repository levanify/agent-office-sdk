import { createHash } from 'node:crypto'
import { readFileSync, readdirSync } from 'node:fs'
import { formatNumber } from '@office/draw'
import { readWorkbook } from '../../sheet/src/file/read-workbook.ts'
import { Calculator, startCalculating } from '../../sheet/src/calculator/calculate.ts'
import { settleWorkbook } from '../../sheet/src/calculator/settle.ts'
import { tokensOf } from '../../sheet/src/calculator/formula-tree.ts'
import { shownValue } from '../../sheet/src/model/cell.ts'

// Opens every test model, works out every formula and compares with what Excel saved. It prints counts only, and nothing from the models.
const folder = new URL('../../../test-files/', import.meta.url), only = process.argv[2], seen = new Set()
const files = readdirSync(folder).filter((name) => name.endsWith('.xlsx') && !name.startsWith('~')).sort().filter((name) => {
  const hash = createHash('md5').update(readFileSync(new URL(name, folder))).digest('hex')
  return seen.has(hash) ? false : seen.add(hash)
})
const dayIn = (time, timeZone) => new Intl.DateTimeFormat('en-CA', { timeZone }).format(new Date(time))
const isError = (value) => typeof value === 'object' && value !== null
const text = (value, format, date1904) => isError(value) ? value.error : formatNumber(value, format, { date1904 }).text
export function judge(ours, excel, format, date1904) {
  if (ours === excel || isError(ours) && isError(excel) && ours.error === excel.error) return 'identical'
  if (typeof ours !== 'number' || typeof excel !== 'number') return isError(ours) ? `different: we say ${ours.error}` : isError(excel) ? `different: Excel says ${excel.error}` : 'different: another kind of value'
  if (excel === 0 || ours === 0) return 'different: zero on one side'
  if (ours.toPrecision(14) === excel.toPrecision(14) || Math.abs(ours - excel) <= 5e-15 * Math.abs(excel)) return text(ours, format, date1904) === text(excel, format, date1904) ? 'same to 14 digits' : 'different: another text in the cell'
  return Math.abs(ours - excel) < 1e-10 * Math.abs(excel) ? 'different: after 10 digits' : 'different: another number'
}
// Types other numbers and copies formulas at random places, and then has a second calculator work everything out from the start.
function editAtRandom(book, seed) {
  let n = seed * 7_919
  const random = (most) => { n = (Math.imul(n, 1_103_515_245) + 12_345) >>> 0; return Math.floor(n / 4_294_967_296 * most) }
  const inputs = [], formulas = [], times = [], sizes = []
  for (const sheet of book.sheets) for (const [row, cells] of sheet.filledRows) for (const [column, cell] of cells) if (typeof cell.typed === 'number' && cell.formula === undefined && cell.spilledFrom === undefined) inputs.push([sheet, row, column]); else if (cell.formula?.kind === 'plain') formulas.push([sheet, row, column])
  const put = ([sheet, row, column], next) => { book.putCell(sheet.id, row, column, { ...sheet.cell(row, column), ...next }) }
  for (let i = 0; i < editsOfEachModel && inputs.length > 0; i++) {
    if (i % 5 === 4 && formulas.length > 0) {
      const from = formulas[random(formulas.length)], to = formulas[random(formulas.length)], sheet = from[0]
      put([sheet, to[1], to[2]].every((x) => x !== undefined) && sheet === to[0] ? to : from, { typed: null, formula: sheet.cell(from[1], from[2]).formula, result: undefined })
    } else { const at = inputs[random(inputs.length)], { typed } = at[0].cell(at[1], at[2]); put(at, { typed: i % 7 === 6 ? 0 : typed === 0 ? 1 : typed * 1.1 }) }
    const start = performance.now(), settled = settleWorkbook(book, { now: '2026-01-01T00:00:00', fresh: 'no' })
    times.push(performance.now() - start)
    sizes.push(settled?.count ?? 0)
  }
  const fresh = new Calculator(book), at = (list, part) => [...list].sort((a, b) => a - b)[Math.floor((list.length - 1) * part)] ?? 0
  return { edits: times.length, 'edit, half under': +at(times, 0.5).toFixed(1), 'nearly all under': +at(times, 0.95).toFixed(1), 'slowest edit': +at(times, 1).toFixed(1), 'most cells moved': at(sizes, 1), 'not as a full calculation': fresh.differences().length }
}
const rows = [], kinds = {}, functions = {}, knownDifferences = 32, editsOfEachModel = 150
for (const [index, name] of files.entries()) {
  if (only !== undefined && String(index + 1) !== only) continue
  const bytes = readFileSync(new URL(name, folder)), t0 = performance.now(), { book } = readWorkbook(bytes, { title: 'Model', zone: 'America/New_York' }), t1 = performance.now()
  const properties = new TextDecoder().decode(book.keptPart('docProps/core.xml') ?? new Uint8Array()), savedAt = /<dcterms:modified[^>]*>([^<]+)/.exec(properties)?.[1]
  if (savedAt !== undefined) book.putCalculation({ ...book.calculation, day: `${dayIn(savedAt, 'America/New_York')}T12:00:00` })
  const before = new Map()
  for (const sheet of book.sheets) for (const [row, cells] of sheet.filledRows) for (const [column, cell] of cells) if (cell.result !== undefined) before.set(`${sheet.id}/${row}/${column}`, cell.result)
  const t2 = performance.now(), calculator = startCalculating(book), t3 = performance.now()
  const count = {}, add = (kind) => { count[kind] = (count[kind] ?? 0) + 1 }
  const { cells } = calculator.workings
  for (const node of cells.all) {
    if (!node.calculates) continue
    const saved = before.get(node.name), cell = cells.cellOf(node)
    if (saved === undefined || saved.state === 'missing') { add('no saved result'); continue }
    if (node.state !== 'calculated') { add('only Excel can tell'); continue }
    const kind = judge(node.value, saved.value, book.style(cell.style).numberFormat, book.calculation.date1904)
    add(kind.startsWith('different') ? 'different' : kind)
    if (kind.startsWith('different')) {
      kinds[kind] = (kinds[kind] ?? 0) + 1
      for (const f of new Set(cell.formula === undefined ? ['(spilled)'] : tokensOf(cell.formula).flatMap((t) => t.kind === 'word' && t.called ? [t.text] : []))) functions[f] = (functions[f] ?? 0) + 1
    }
  }
  book.putCalculation(book.calculation)
  const t4 = performance.now(), everything = settleWorkbook(book, { now: '2026-01-01T00:00:00', fresh: 'no' }), t5 = performance.now()
  const edited = editAtRandom(book, index + 1)
  rows.push({ file: index + 1, filled: cells.all.length, ...count, differences: calculator.differences().length, loops: calculator.loops().length, 'moved again': everything?.count ?? 0, read: Math.round(t1 - t0), 'open and compare': Math.round(t3 - t2), everything: Math.round(t5 - t4), ...edited })
}
console.table(rows)
const total = {}
for (const row of rows) for (const [key, n] of Object.entries(row)) if (typeof n === 'number' && key !== 'file') total[key] = (total[key] ?? 0) + n
console.log('in all', total)
console.log('kinds of difference', kinds)
console.log('functions in the cells that differ', functions)
if ((total.different ?? 0) > knownDifferences || total['not as a full calculation'] > 0) process.exitCode = 1
