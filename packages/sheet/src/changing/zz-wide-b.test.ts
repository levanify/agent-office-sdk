import { refuse, type Place, type RawEdit, type Recorded, type StoredEdit } from '@office/core'
import { describe, expect, it } from 'vitest'
import { columnLetters } from '../model/address.ts'
import type { Cell } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import { placeOfCell } from '../model/place.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { writeFormula } from '../calculator/formula-text.ts'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { atNine, calculated, contextOf, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { randomEdit, randomFrom, type Random } from './random-edits.ts'

const rich = calculated(), plain = calculated(writtenWorkbook({ sheets: { Plan: Object.fromEntries(Array.from({ length: 8 }, (_, i) => [[`A${i + 1}`, i], [`B${i + 1}`, 10 * i], [`C${i + 1}`, 100 * i]] as const).flat()) } }))
interface Spot { readonly sheet: SheetId; readonly row: RowKey; readonly column: ColumnKey }
interface Said { readonly spot: Spot; readonly says: string }
type Cells = ReadonlyMap<Place, Said>
function saysOf(book: WorkbookReader, sheet: SheetReader, { typed, formula, spilledFrom }: Cell): string {
  if (spilledFrom !== undefined) return 'null'
  if (formula === undefined) return JSON.stringify(typed)
  const isAcross = formula.parts.some((part) => typeof part !== 'string' && 'lastSheet' in part && part.lastSheet !== undefined)
  return JSON.stringify(['=', isAcross ? writeFormula(formula, { book, sheet }) : formula.parts])
}
function cellsOf(book: WorkbookReader): Cells {
  const found = new Map<Place, Said>()
  for (const sheet of book.sheets) for (const [row, line] of sheet.filledRows) for (const [column, cell] of line) if (saysOf(book, sheet, cell) !== 'null') found.set(placeOfCell(sheet.id, row, column), { spot: { sheet: sheet.id, row, column }, says: saysOf(book, sheet, cell) })
  return found
}
const isThere = (book: WorkbookReader, { sheet: id, row, column }: Spot): boolean => { const sheet = book.sheet(id); return sheet?.rows.positionOf(row) !== undefined && sheet.columns.positionOf(column) !== undefined }
interface Both { readonly refused: boolean; readonly lost: readonly string[] }
function overwritten(file: OpenSheet, base: Cells, other: Recorded, mine: readonly StoredEdit[]): Both {
  const between = cellsOf(file.reader), theirs = [...between].filter(([place, { says }]) => base.get(place)?.says !== says && !says.includes('#REF!'))
  const saved = file.accept(mine, atNine, { allow: (touches) => (file.clashes(touches, other.touched) ? refuse('changed_since', 'Somebody else has changed this') : undefined) })
  if ('refusal' in saved) return { refused: true, lost: [] }
  const after = cellsOf(file.reader)
  return { refused: false, lost: theirs.flatMap(([place, { spot, says }]) => {
    const now = after.get(place)?.says
    if (!isThere(file.reader, spot)) return [`${place} ${says} is gone`]
    return now === says || now?.includes('#REF!') === true ? [] : [`${place} ${says} became ${now ?? 'empty'}`]
  }) }
}
function bothSave(start: Uint8Array, theirs: readonly RawEdit[], mine: readonly RawEdit[]): Both | undefined {
  const file = openSheet(start), base = cellsOf(file.reader), tried = file.request(mine, contextOf('u_2', 'b'), atNine)
  if ('refusal' in tried) return undefined
  file.takeBack(tried)
  const other = file.request(theirs, contextOf('u_1', 'a'), atNine)
  return 'refusal' in other ? undefined : overwritten(file, base, other, tried.edits)
}
const sheets = ['Revenue', 'Deals', 'Model'] as const
function batchOf(random: Random): readonly RawEdit[] {
  const sheet = sheets[random(sheets.length)] ?? 'Deals', row = (): number => 1 + random(12), letter = (): string => columnLetters(1 + random(6))
  const line = (): RawEdit => [
    { edit: 'insertRows', before: `${sheet}!${row()}`, count: 1 + random(3) }, { edit: 'deleteRows', rows: `${sheet}!${row()}` }, { edit: 'insertColumns', before: `${sheet}!${letter()}`, count: 1 },
  ][random(4)] ?? { edit: 'deleteColumns', columns: `${sheet}!${letter()}` }
  const write = (): RawEdit => (random(3) === 0 ? randomEdit(random) : { edit: 'setCells', at: `${sheet}!${letter()}${row()}`, values: Array.from({ length: 1 + random(3) }, () => Array.from({ length: 1 + random(2) }, () => 1_000 + random(9_000))) })
  return Array.from({ length: 2 + random(3) }, () => (random(2) === 0 ? line() : write()))
}
const type = (at: string, value: string | number): RawEdit => ({ edit: 'setCells', at, values: [[value]] })
describe('a batch that moves rows and then writes, beside somebody else who writes', () => {
  it.each<readonly [string, readonly RawEdit[]]>([
    ['rows inserted above', [{ edit: 'insertRows', before: 'Plan!2', count: 3 }, type('Plan!B5', 5)]],
    ['rows inserted directly above', [{ edit: 'insertRows', before: 'Plan!5', count: 3 }, type('Plan!B5', 5)]],
    ['rows deleted above', [{ edit: 'deleteRows', rows: 'Plan!2:3' }, type('Plan!B5', 5)]],
    ['the row before and the row after deleted', [{ edit: 'deleteRows', rows: 'Plan!4' }, { edit: 'deleteRows', rows: 'Plan!6' }, type('Plan!B5', 5)]],
    ['a column inserted before', [{ edit: 'insertColumns', before: 'Plan!A', count: 2 }, type('Plan!B5', 5)]],
    ['a column deleted before', [{ edit: 'deleteColumns', columns: 'Plan!A' }, type('Plan!B5', 5)]],
    ['rows inserted, and a block written over them', [{ edit: 'insertRows', before: 'Plan!3', count: 2 }, { edit: 'setCells', at: 'Plan!A4', values: [[1, 2], [3, 4], [5, 6]] }]],
    ['rows inserted, and the row itself deleted', [{ edit: 'insertRows', before: 'Plan!2', count: 3 }, { edit: 'deleteRows', rows: 'Plan!5' }]],
  ])('E03 never overwrites the number of the other: %s', (_, mine) => {
    for (const theirs of [
      [type('Plan!B5', 77)], [{ edit: 'setCells', at: 'Plan!B4', values: [[76], [77], [78]] }], [{ edit: 'insertRows', before: 'Plan!1', count: 1 }, type('Plan!B5', 77)],
      [{ edit: 'setCells', at: 'Plan!B4', values: [[76], [77], [78]] }, { edit: 'deleteRows', rows: 'Plan!6' }], [{ edit: 'deleteRows', rows: 'Plan!4' }, { edit: 'insertRows', before: 'Plan!5', count: 2 }, type('Plan!B5', 77)],
    ]) expect([bothSave(plain, theirs, mine), bothSave(plain, mine, theirs)]).toEqual([{ refused: true, lost: [] }, { refused: true, lost: [] }])
  })
  it.each(Array.from({ length: 80 }, (_, i) => i + 8))('E03 overwrites nothing that the other wrote without asking, for any two batches (%i of 8)', (part) => {
    const wrong: unknown[] = [], count = { asked: 0, both: 0 }
    for (let seed = part * 60 + 1; seed <= part * 60 + 60; seed++) {
      const random = randomFrom(seed * 7_919), theirs = batchOf(random), mine = batchOf(random), ended = bothSave(rich, theirs, mine)
      if (ended?.refused === true) count.asked++; else if (ended !== undefined) count.both++
      if (ended !== undefined && ended.lost.length > 0) wrong.push({ seed, theirs, mine, lost: ended.lost })
    }
    expect(wrong).toEqual([])
    expect(Math.min(count.asked, count.both)).toBeGreaterThan(2)
  }, 120_000)
})
