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
const answer = (book: Book, edit: Parameters<Book['edit']>[0][number]) => {
  const said = book.edit([edit])
  return isRefusal(said) ? said.refused : 'done'
}
const inspected = (book: Book) => {
  const [found] = done(book.objects('Sheet1!B1')).objects
  return { locked: found?.cell?.protection?.locked, numberFormat: found?.numberFormat }
}
const prices = () => {
  const book = workbooks.create('Prices', author)
  done(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: [[2, 5]] },
      { edit: 'setStyle', range: 'Sheet1!A1', numberFormat: '0.00' },
    ]),
  )
  return book
}

it('S07 changes a number format on a protected sheet that allows it, but not the lock of a cell [cap:CMD-SPREADSHEET-SET-STYLE]', () => {
  const book = prices()
  done(book.edit([{ edit: 'protectSheet', sheet: 'Sheet1', on: true, allowed: ['formatCells'] }]))
  expect([
    answer(book, { edit: 'setStyle', range: 'Sheet1!B1', locked: false }),
    answer(book, { edit: 'setStyle', range: 'Sheet1!B1', numberFormat: '0.0' }),
    inspected(book),
  ]).toEqual(['not_allowed', 'done', { locked: true, numberFormat: '0.0' }])
  book.dispose()
})

it('S07 keeps the display code of an open cell when the sheet does not let a paste format it [cap:SH-12]', () => {
  const book = prices(),
    before = inspected(book).numberFormat
  done(book.edit([{ edit: 'protectSheet', sheet: 'Sheet1', on: true, editable: 'Sheet1!A1:B1' }]))
  answer(book, { edit: 'copyCells', from: 'Sheet1!A1', to: 'Sheet1!B1', what: 'formats' })
  expect(inspected(book).numberFormat).toBe(before)
  book.dispose()
})

it('S19 leaves an input cell open when a locked cell is pasted over it [cap:CMD-SPREADSHEET-COPY-CELLS]', () => {
  const book = prices()
  done(
    book.edit([
      { edit: 'protectSheet', sheet: 'Sheet1', on: true, allowed: ['formatCells'], editable: 'Sheet1!B1' },
      { edit: 'copyCells', from: 'Sheet1!A1', to: 'Sheet1!B1', what: 'formats' },
    ]),
  )
  expect([answer(book, { edit: 'setCells', at: 'Sheet1!B1', values: [[7]] }), inspected(book)]).toEqual([
    'done',
    { locked: false, numberFormat: '0.00' },
  ])
  book.dispose()
})
