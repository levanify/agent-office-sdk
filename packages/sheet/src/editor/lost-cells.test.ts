import { Schema } from 'effect'
import { UserText } from '@office/core'
import { type SeenLink, atOnce } from '@office/draw/editor'
import { expect, it } from 'vitest'
import { writeCell, writtenWorkbook } from '../calculator/written-workbook.ts'
import { shownValue, type Scalar } from '../model/cell.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { placeAt } from '../read/places.ts'
import { valueAt } from '../read/values-at.ts'
import { LostCells } from './lost-cells.ts'
import { Uses } from './waiting-marks.ts'

type Source = Pick<SeenLink, 'state' | 'at'>
const linkAt = (book: Workbook, address: string, state: Source['state']): Source => {
  const at = placeAt(book, address)
  if (at === undefined) throw new Error(address)
  return { at: Schema.decodeUnknownSync(UserText)(at), state }
}
const said = (book: WorkbookReader, ...addresses: readonly string[]): readonly string[] =>
  addresses.map((a) => valueAt(book, a)?.shown.flat().join() ?? 'nowhere')
const inRows = (book: WorkbookReader): readonly Scalar[] =>
  book.sheets.flatMap((s) => [...s.filledRows.values()].flatMap((line) => [...line.values()].map(shownValue)))
function office(book: Workbook): {
  readonly lost: LostCells
  readonly told: () => number
  readonly look: (version: number, links: readonly Source[]) => WorkbookReader
} {
  const uses = new Uses(),
    count = { told: 0 },
    lost = new LostCells(
      (changed, done) => {
        atOnce(uses.scan(book))
        done(atOnce(uses.after(book, changed)))
      },
      () => {
        count.told++
      },
    )
  return {
    lost,
    told: () => count.told,
    look: (version, links) => {
      lost.look(version, links)
      return lost.shown(book, version)
    },
  }
}
const written = (): Workbook =>
  writtenWorkbook({
    sheets: {
      One: { A1: 80, B1: { formula: '=A1*2', saved: 160 }, C1: { formula: '=SUM(A1:B1)', saved: 240 }, D1: 6, A2: 7 },
      Two: { A1: { formula: '=One!C1', saved: 240 }, B1: { formula: '=One!D1', saved: 6 } },
    },
  })

it('L03 N02 a number whose source is gone, and everything worked out from it, reads as an error wherever the open file is read', () => {
  const book = written(),
    { look, told, lost } = office(book),
    gone = [linkAt(book, 'One!A1', 'gone')]
  expect(look(1, [linkAt(book, 'One!A1', 'changed')])).toBe(book)
  const shown = look(1, gone)
  expect(said(shown, 'One!A1', 'One!B1', 'One!C1', 'One!D1', 'One!A2', 'Two!A1', 'Two!B1')).toEqual([
    '#REF!',
    '#REF!',
    '#REF!',
    '6',
    '7',
    '#REF!',
    '6',
  ])
  expect(inRows(shown).filter((v) => typeof v === 'number')).toEqual([6, 7, 6])
  expect(told()).toBeGreaterThan(0)
  const before = told()
  expect(look(1, gone)).toBe(shown)
  expect(told()).toBe(before)
  const [one] = book.sheets,
    at = { row: one?.rows.keyAt(1), column: one?.columns.keyAt(2) }
  expect(
    one === undefined || at.row === undefined || at.column === undefined ? '' : lost.saysAt(one.id, at.row, at.column),
  ).toMatch(/uses a number that is gone/)
  expect(said(book, 'One!A1', 'One!B1')).toEqual(['80', '160'])
})
it('L03 the numbers are back when the source is back, and a formula that stops using the lost number shows its result', () => {
  const book = written(),
    { look } = office(book),
    gone = [linkAt(book, 'One!A1', 'gone')]
  expect(said(look(1, gone), 'One!B1')).toEqual(['#REF!'])
  writeCell(book, 'One', 'B1', { formula: '=D1*2', saved: 12 })
  expect(said(look(2, gone), 'One!A1', 'One!B1', 'One!C1')).toEqual(['#REF!', '12', '#REF!'])
  expect(look(3, [linkAt(book, 'One!A1', 'current')])).toBe(book)
})
