import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function author() {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-23T09:00:00.000Z',
      author: 'local',
      ids: { next: () => 'local' + ++next },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Book = ReturnType<typeof workbooks.create>
const read = (book: Book, at: string) =>
  done(done(book.range(at)).read()).cells.map((row) => row.map((cell) => cell.value ?? null))

const cells = (book: Book, at: string) => done(done(book.range(at)).read()).cells

it('S01 cleans spaces in place as TRIM does and leaves breaks, hard spaces, numbers and formulas alone [cap:SH-28]', () => {
  const book = workbooks.create('Imported', author()),
    range = 'Sheet1!A1:B5'
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['  North   East ', '="  a  b "'],
          ['\u00a0Paid\u00a0  in\tfull ', 1234.5],
          ['Line one  \n  line two', { kind: 'text', text: ' 007 ' }],
          ['   ', true],
          ['Already clean', null],
        ],
      },
      { edit: 'setCells', at: 'Sheet1!D1', values: [['=TRIM(A1)', '=TRIM(A2)', '=TRIM(A3)', '=LEN(A1)']] },
      { edit: 'setTextStyle', at: 'Sheet1!A1', from: 0, to: 8, font: { bold: true } },
    ]),
  )
  const before = read(book, range),
    asTrim = read(book, 'Sheet1!D1:F1')[0]
  done(book.edit([{ edit: 'clearCells', range, what: 'spaces' }]))
  const cleaned = [
    ['North East', '  a  b '],
    ['\u00a0Paid\u00a0 in\tfull', 1234.5],
    ['Line one \n line two', '007'],
    [null, true],
    ['Already clean', null],
  ]
  const copy = done(workbooks.importOffice(done(book.exportOffice()).bytes, 'Imported.xlsx', author()))
  for (const file of [book, copy]) {
    expect(read(file, range)).toEqual(cleaned)
    expect(cells(file, 'Sheet1!A1')).toMatchObject([
      [{ runs: [{ text: 'North ', font: { bold: true } }, { text: 'East' }] }],
    ])
    expect(cells(file, 'Sheet1!A4')).toMatchObject([[{ state: 'empty' }]])
    expect(read(file, 'Sheet1!G1')).toEqual([[10]])
  }
  expect(cleaned.slice(0, 3).map(([text]) => text)).toEqual(asTrim ?? [])
  done(book.undo())
  expect(read(book, range)).toEqual(before)
  done(book.redo())
  expect(read(book, range)).toEqual(cleaned)
  done(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!A5', values: [[' Locked ']] },
      { edit: 'protectSheet', sheet: 'Sheet1', on: true },
    ]),
  )
  expect(book.edit([{ edit: 'clearCells', range, what: 'spaces' }])).toHaveProperty('refused', 'not_allowed')
  expect(read(book, 'Sheet1!A5')).toEqual([[' Locked ']])
  copy.dispose()
  book.dispose()
})
