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
function clashesMissed(start: Uint8Array, theirs: readonly RawEdit[], mine: readonly RawEdit[]): { readonly asked: boolean; readonly missed: boolean } | undefined {
  const file = openSheet(start), tried = file.request(mine, contextOf('u_2', 'b'), atNine)
  if ('refusal' in tried) return undefined
  file.takeBack(tried)
  const other = file.request(theirs, contextOf('u_1', 'a'), atNine)
  if ('refusal' in other) return undefined
  const clashing = (edits: readonly StoredEdit[]): boolean | undefined => {
    const seen: boolean[] = [], ended = file.accept(edits, atNine, { allow: (touches) => { seen.push(file.clashes(touches, other.touched)); return undefined } })
    if ('refusal' in ended) return undefined
    made.push(ended)
    return seen.includes(true)
  }
  const made: Recorded[] = [], together = clashing(tried.edits)
  for (const change of made.splice(0).reverse()) file.takeBack(change)
  const apart = tried.edits.map((edit) => clashing([edit])).includes(true)
  return together === undefined ? undefined : { asked: apart, missed: apart && !together }
}

const labels = (random: Random): RawEdit => { const at = `${sheets[random(3)] ?? 'Deals'}!${columnLetters(1 + random(6))}${1 + random(10)}`, one = ['="USD m"', '=IF(B3>5000,"EUR m","USD k")', 'GBP bn', '="FY"&27', 2027, '=A2', '=C1', 'Total', '="% of "&A1', 12][random(10)] ?? 1; return { edit: 'setCells', at, values: [[one, one]] } }
describe('x', () => { it.each(Array.from({ length: 40 }, (_, i) => i))('miss %i', (part) => {
  const wrong: unknown[] = []; let asked = 0
  for (let seed = part * 60 + 1; seed <= part * 60 + 60; seed++) {
    const random = randomFrom(seed * 104_729), make = () => batchOf(random).flatMap((e) => (random(2) === 0 ? [e, labels(random)] : [labels(random), e])), theirs = make(), mine = make(), ended = clashesMissed(rich, theirs, mine)
    if (ended?.asked === true) asked++
    if (ended?.missed === true) wrong.push({ seed, theirs, mine })
  }
  expect({ wrong }).toEqual({ wrong: [] }); expect(asked).toBeGreaterThan(5)
}, 400_000) })
