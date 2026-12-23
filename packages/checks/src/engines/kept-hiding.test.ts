import { isRefusal, type Refusal } from '@office/core'
import { unpackFiles } from '@office/ooxml'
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
const hidden = (book: Book) => {
  const sheet = unpackFiles(done(book.exportOffice()).bytes).get('xl/worksheets/sheet1.xml')
  return [...new TextDecoder().decode(sheet).matchAll(/<row [^>]*>/g)].flatMap(([row]) =>
    row.includes('hidden="1"') ? [Number(/ r="(\d+)"/.exec(row)?.[1])] : [],
  )
}
const grouped = () => {
  const book = workbooks.create('Budget', author)
  done(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: [['Amount'], [10], [20], [30], [40], [50]] },
      { edit: 'setGroup', rows: 'Sheet1!2:5', level: 1 },
    ]),
  )
  return book
}
const fold = (book: Book, closed: boolean) => done(book.edit([{ edit: 'setGroup', rows: 'Sheet1!2:5', closed }]))

it('S08 keeps a row hidden by hand when its group is folded and opened again [cap:CMD-SPREADSHEET-SET-GROUP]', () => {
  const book = grouped()
  done(book.edit([{ edit: 'setHidden', rows: 'Sheet1!3:3', hidden: true }]))
  fold(book, true)
  const folded = hidden(book)
  fold(book, false)
  expect([folded, hidden(book)]).toEqual([[2, 3, 4, 5], [3]])
  book.dispose()
})

it('S08 keeps a row of no height hidden when its group is folded and opened again [cap:CMD-SPREADSHEET-SET-SIZE]', () => {
  const book = grouped()
  done(book.edit([{ edit: 'setSize', rows: 'Sheet1!4:4', size: 0 }]))
  fold(book, true)
  const folded = hidden(book)
  fold(book, false)
  expect([folded, hidden(book)]).toEqual([[2, 3, 4, 5], [4]])
  book.dispose()
})
