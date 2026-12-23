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

it('S19 counts a single number, date, weekday, quarter and numbered name backwards when it is filled up or left [cap:SH-08]', () => {
  const book = workbooks.create('Backwards', author()),
    day = (date: string) => ({ kind: 'date', date }) as const
  done(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!A4', values: [[5, day('2024-03-01'), 'Mon', 'Q1', 'Item 5', 10]] },
      { edit: 'setCells', at: 'Sheet1!F3', values: [[8]] },
      { edit: 'setCells', at: 'Sheet1!D8', values: [['March']] },
    ]),
  )
  const march = Number(read(book, 'Sheet1!B4')[0]?.[0]),
    before = read(book, 'Sheet1!A1:F8')
  done(book.edit([{ edit: 'fillCells', range: 'Sheet1!A1:E4', direction: 'up', mode: 'series' }]))
  expect(read(book, 'Sheet1!A1:E4')).toEqual([
    [2, march - 3, 'Fri', 'Q2', 'Item 2'],
    [3, march - 2, 'Sat', 'Q3', 'Item 3'],
    [4, march - 1, 'Sun', 'Q4', 'Item 4'],
    [5, march, 'Mon', 'Q1', 'Item 5'],
  ])
  expect(done(done(book.range('Sheet1!B3')).read()).cells).toMatchObject([[{ shown: '2024-02-29' }]])
  done(book.edit([{ edit: 'fillCells', range: 'Sheet1!F1:F4', direction: 'up', mode: 'series', from: 2 }]))
  expect(read(book, 'Sheet1!F1:F4')).toEqual([[4], [6], [8], [10]])
  done(book.edit([{ edit: 'fillCells', range: 'Sheet1!A8:D8', direction: 'left', mode: 'series' }]))
  expect(read(book, 'Sheet1!A8:D8')).toEqual([['December', 'January', 'February', 'March']])
  const filled = read(book, 'Sheet1!A1:F8'),
    copy = done(workbooks.importOffice(done(book.exportOffice()).bytes, 'Backwards.xlsx', author()))
  expect(read(copy, 'Sheet1!A1:F8')).toEqual(filled)
  for (let i = 0; i < 3; i++) done(book.undo())
  expect(read(book, 'Sheet1!A1:F8')).toEqual(before)
  for (let i = 0; i < 3; i++) done(book.redo())
  expect(read(book, 'Sheet1!A1:F8')).toEqual(filled)
  done(book.edit([{ edit: 'fillCells', range: 'Sheet1!A4:A6', direction: 'down', mode: 'series' }]))
  expect(read(book, 'Sheet1!A4:A6')).toEqual([[5], [6], [7]])
  copy.dispose()
  book.dispose()
})
