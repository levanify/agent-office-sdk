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

it('S03 deletes the rows whose calculated keys repeat and brings them back [cap:CMD-SPREADSHEET-DELETE-ROWS]', () => {
  const book = workbooks.create('Codes', author),
    rows = 'Sheet1!A1:B4'
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Code', 'Owner'],
          ['=1+1', 'First'],
          [2, 'Repeat'],
          ['="2"', 'Text'],
        ],
      },
    ]),
  )
  const before = values(book, rows)
  book.edit([{ edit: 'deleteRows', rows, duplicates: { keys: ['A'] } }])
  expect(values(book, rows)).toEqual([
    ['Code', 'Owner'],
    [2, 'First'],
    ['2', 'Text'],
    [null, null],
  ])
  done(book.undo())
  expect(values(book, rows)).toEqual(before)
  book.dispose()
})
