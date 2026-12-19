import { mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { checkPackage, OfficePackage } from '../../ooxml/src/public.ts'
import { readFormula } from '../../sheet/src/calculator/formula-text.ts'
import { columnKey, rowKey } from '../../sheet/src/model/ids.ts'
import { readWorkbook } from '../../sheet/src/file/read-workbook.ts'
import { openSnapshot, saveSnapshot } from '../../sheet/src/file/snapshot.ts'
import { writeWorkbook } from '../../sheet/src/file/write-workbook.ts'
import { changesOf, inWords, notAllowed } from '../src/engines/kept-parts.ts'
import { mayChange } from '../src/engines/single-edits.data.ts'
import { differences } from './same-workbook.mjs'

const root = new URL('../../../', import.meta.url).pathname, [folder = join(root, 'test-files'), out] = process.argv.slice(2)
const how = { copy: 'full', now: '2026-12-19T00:00:00Z' }, options = { title: 'Book', zone: 'UTC' }
const timed = (work) => { const start = performance.now(), result = work(); return [result, Math.round(performance.now() - start)] }
const equal = (a, b) => Buffer.compare(a, b) === 0
let failed = 0

const styled = (book, cell) => book.numberOfStyle({ ...book.style(cell.style), font: { ...book.style(cell.style).font, bold: true, size: 13 }, fill: { pattern: 'solid', colour: { rgb: '#FFE699' } }, numberFormat: '0.000%' })
function change(book) {
  let n = 0
  for (const sheet of book.sheets) {
    const places = [...sheet.filledRows].flatMap(([row, cells]) => [...cells.keys()].map((column) => [row, column]))
    for (let i = 7; i < places.length; i += 997) {
      const [row, column] = places[i], cell = sheet.cell(row, column), at = { book, sheet, row: sheet.rows.positionOf(row), column: sheet.columns.positionOf(column) }
      if (cell.spilledFrom !== undefined || cell.formula?.area !== undefined) continue
      const plain = { typed: null, rich: undefined, formula: undefined, result: undefined, spilledFrom: undefined, style: cell.style }
      const next = [
        { ...plain, typed: 1234.5 + i }, { ...plain, typed: `  text _x000D_ ${i} & <b> \u{1F600}\n2 ` }, { ...plain, formula: readFormula('=ROW()*2+A1', at), result: { state: 'calculated', value: 3 } }, { ...cell, style: styled(book, cell) }, undefined,
        { ...plain, typed: true }, { ...plain, typed: { error: '#N/A' } },
      ][n % 7]
      book.putCell(sheet.id, row, column, next)
      n++
    }
  }
  return n
}
function reshape(book) {
  const [first] = book.sheets.filter((s) => s.used.rows > 30), last = book.sheets.at(-1)
  if (first === undefined || last === undefined) return
  book.insertRows(first.id, first.rows.keyAt(12), [{ first: rowKey(2_000_001), count: rowKey(3) }])
  book.removeRows(first.id, [{ first: first.rows.keyAt(22), count: rowKey(2) }], [{ first: rowKey(3_000_001), count: rowKey(2) }], false)
  book.insertColumns(first.id, first.columns.keyAt(3), [{ first: columnKey(100_001), count: columnKey(1) }])
  last.rename(`It's "new" & <odd>`)
  book.moved()
}
function report(number, name, book, original, originalBytes) {
  const [written, saving] = timed(() => writeWorkbook(book, how)), again = writeWorkbook(book, how), [read, opening] = timed(() => readWorkbook(written.bytes, options).book), found = differences(book, read), faults = checkPackage(OfficePackage.open(written.bytes), original)
  const [snapshot, packing] = timed(() => saveSnapshot(book)), [opened, unpacking] = timed(() => openSnapshot(snapshot)), kept = equal(writeWorkbook(opened, how).bytes, written.bytes), stable = equal(written.bytes, again.bytes), lost = differences(book, opened)
  const kinds = new Map(); for (const f of faults) kinds.set(f.kind, (kinds.get(f.kind) ?? 0) + 1)
  const touched = name === 'unchanged' ? inWords(notAllowed(changesOf(originalBytes, written.bytes), mayChange.nothing), false) : []
  const bad = touched.length + Object.keys(found).length + Object.keys(lost).length + faults.length + (stable && kept ? 0 : 1)
  if (bad > 0) failed++
  console.log(`${number} ${name.padEnd(9)} save ${saving} ms, open ${opening} ms, snapshot save ${packing} ms, open ${unpacking} ms, ${Math.round(snapshot.length / 1000)} kB; original bytes ${equal(written.bytes, originalBytes)}, same twice ${stable}, same from snapshot ${kept}, not current ${written.notCurrent.length}`)
  if (bad > 0) console.log('   differences', JSON.stringify(found), 'snapshot', JSON.stringify(lost), 'faults', JSON.stringify(Object.fromEntries(kinds)), 'parts and elements', touched.slice(0, 12).join('; '))
  if (out !== undefined) { mkdirSync(join(out, name), { recursive: true }); writeFileSync(join(out, name, `${number}.xlsx`), written.bytes) }
}
for (const [i, file] of readdirSync(folder).filter((f) => /\.xls[xm]$/.test(f) && !f.startsWith('~')).sort().entries()) {
  const bytes = new Uint8Array(readFileSync(join(folder, file))), original = OfficePackage.open(bytes), [opened, ms] = timed(() => readWorkbook(bytes, options)), { book } = opened
  let cells = 0; for (const s of book.sheets) for (const r of s.filledRows.values()) cells += r.size
  console.log(`${i + 1} ${cells} cells, ${book.sheets.length} sheets, ${book.styles.length} styles, ${book.names.length} names, ${book.unknownParts.length} unknown parts, opened in ${ms} ms`)
  if (out !== undefined) { mkdirSync(join(out, 'original'), { recursive: true }); writeFileSync(join(out, 'original', `${i + 1}.xlsx`), bytes) }
  report(i + 1, 'unchanged', book, original, bytes)
  change(book)
  report(i + 1, 'edited', book, original, bytes)
  reshape(book)
  report(i + 1, 'reshaped', book, original, bytes)
}
console.log(failed === 0 ? 'round trip: everything came back' : `round trip: ${failed} with differences`)
process.exitCode = failed === 0 ? 0 : 1
