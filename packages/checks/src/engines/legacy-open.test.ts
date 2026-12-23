import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { flatCompound } from './compound-bytes.ts'
import { closing, formula, legacyFile, legacyStream, number, opening, record, words } from './legacy-stream.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const open = (bytes: Uint8Array) => accepted(workbooks.importOffice(bytes, 'Older.xls', { context: shelfContext }))
type Book = ReturnType<typeof open>
const read = (book: Book, at: string) =>
  accepted(accepted(book.range(at)).read()).cells.map((row) => row.map((cell) => cell.error ?? cell.value))
const formulas = (book: Book, at: string) =>
  accepted(accepted(book.range(at)).read()).cells.map((row) => row.map((cell) => cell.formula))
const local = (column: number) => [0x44, 0, 0, column, 0xc0],
  twice = [...local(0), 0x1e, 2, 0, 5]

it('F02 keeps the formulas that an older program stored under its own record numbers [cap:SH-74]', () => {
  const book = open(
    legacyFile(
      legacyStream([
        {
          name: 'Plan',
          records: [
            number(0, 0, 21),
            formula(6, 0, 1, 42, twice),
            formula(0x206, 0, 2, 42, twice),
            formula(0x406, 0, 3, 'yes', [0x17, 3, 0, 121, 101, 115]),
          ],
        },
      ]),
    ),
  )
  expect(read(book, 'Plan!A1:D1')).toEqual([[21, 42, 42, 'yes']])
  accepted(accepted(book.range('Plan!A1')).set([[4]]))
  expect(read(book, 'Plan!A1:D1')).toEqual([[4, 8, 8, 'yes']])
  book.dispose()
})
it('F02 opens the cells beside a chart and leaves out chart and macro tabs with a notice [cap:SH-74]', () => {
  const drawn = Buffer.concat([opening(0x20), number(0, 0, 999), opening(0x20), number(1, 1, 998), closing, closing]),
    links = [record(0x1ae, words(4, 0x401)), record(0x17, words(2), words(0, 3, 3), words(0, 1, 1))],
    away = (index: number) => [0x5a, index, 0, 0, 0, 0, 0xc0]
  const book = open(
    legacyFile(
      legacyStream(
        [
          {
            name: 'Plan',
            records: [
              number(0, 0, 5),
              drawn,
              number(0, 1, 6),
              formula(6, 0, 2, 7, away(0)),
              formula(6, 0, 3, 1, away(1)),
            ],
          },
          { name: 'Trend', kind: 'chart', records: [number(0, 0, 997)] },
          { name: 'Steps', kind: 'macro', records: [number(0, 0, 1)] },
          { name: 'Totals', records: [number(0, 0, 7)] },
        ],
        links,
      ),
    ),
  )
  expect(accepted(book.outline()).outline.flatMap(({ place }) => (place.includes('!') ? [] : [place]))).toEqual([
    'Plan',
    'Totals',
  ])
  expect(read(book, 'Plan!A1:D2')).toEqual([
    [5, 6, 7, 1],
    [undefined, undefined, undefined, undefined],
  ])
  expect(formulas(book, 'Plan!C1:D1')).toEqual([['=Totals!A1', undefined]])
  accepted(accepted(book.range('Totals!A1')).set([[70]]))
  expect(read(book, 'Plan!C1')).toEqual([[70]])
  const notes = book.notes.join(' ')
  expect(notes).toContain('2 chart or macro tabs were omitted')
  expect(notes).not.toMatch(/Trend|Steps/)
  book.dispose()
})
it('F02 opens the current half of a workbook that was saved for two versions of Excel [cap:SH-74]', () => {
  const older = Buffer.concat([opening(5, 0x500), closing]),
    newer = legacyStream([{ name: 'Plan', records: [number(0, 0, 12)] }])
  const book = open(
    flatCompound(
      new Map([
        ['Book', older],
        ['Workbook', newer],
      ]),
    ),
  )
  expect(read(book, 'Plan!A1')).toEqual([[12]])
  book.dispose()
})
it('F02 opens a workbook whose padding was cut off and refuses one that lost cells [cap:SH-74]', () => {
  const rows = Array.from({ length: 300 }, (_, row) => number(row, 0, row + 1)),
    stream = legacyStream([{ name: 'Plan', records: rows }]),
    whole = Buffer.from(legacyFile(stream)),
    tail = whole.length / 512 - 1,
    count = Math.ceil(stream.length / 512),
    links = whole.subarray(whole.length - 512)
  for (let i = 0; i < count; i++) {
    links.writeUInt32LE(0xffffffff, i * 4)
    links.writeUInt32LE(i === count - 1 ? 0xfffffffe : tail + i + 1, (tail + i) * 4)
  }
  whole.writeUInt32LE(tail, (whole.readUInt32LE(48) + 1) * 512 + 128 + 116)
  const bytes = Buffer.concat([whole, stream])
  expect(bytes.length % 512).not.toBe(0)
  const book = open(bytes)
  expect(read(book, 'Plan!A299:A300')).toEqual([[299], [300]])
  book.dispose()
  const cut = workbooks.importOffice(bytes.subarray(0, -20), 'Older.xls', { context: shelfContext })
  expect(cut).toMatchObject({ refused: 'invalid' })
})
