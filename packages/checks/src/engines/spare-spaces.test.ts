import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

let next = 0
const author = {
  context: () => ({
    now: '2026-12-23T09:00:00.000Z',
    author: 'local',
    ids: { next: () => 'local' + ++next },
    linked: () => undefined,
    upload: () => undefined,
  }),
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Book = ReturnType<typeof workbooks.create>
const values = (book: Book, at: string) =>
  done(done(book.range(at)).read()).cells.map((row) => row.map((cell) => cell.value ?? null))

it('S01 clears only the spare spaces of texts and leaves numbers, formulas and other cells [cap:CMD-SPREADSHEET-CLEAR-CELLS]', () => {
  const book = workbooks.create('Imported', author)
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['  North   East ', 5, ' beside '],
          ['=" x "&1', '   ', ' beside '],
        ],
      },
    ]),
  )
  const before = values(book, 'Sheet1!A1:C2')
  book.edit([{ edit: 'clearCells', range: 'Sheet1!A1:B2', what: 'spaces' }])
  expect(values(book, 'Sheet1!A1:C2')).toEqual([
    ['North East', 5, ' beside '],
    [' x 1', null, ' beside '],
  ])
  done(book.undo())
  expect(values(book, 'Sheet1!A1:C2')).toEqual(before)
  book.dispose()
})
