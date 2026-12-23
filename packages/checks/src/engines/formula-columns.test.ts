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

const formulas = (book: Book, at: string) =>
  done(done(book.range(at)).read()).cells.map((row) => row.map((cell) => cell.formula ?? null))
const orders = () => {
  const book = workbooks.create('Orders', author())
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Item', 'Qty', 'Price', 'Total'],
          ['Tea', 3, 2, null],
          ['Rice', 5, 4, null],
        ],
      },
      { edit: 'setTable', range: 'Sheet1!A1:D3', name: 'Orders' },
      { edit: 'setCells', at: 'Sheet1!G1', values: [['=SUM(Orders[Total])']] },
    ]),
  )
  return book
}

it('S11 carries a column of formulas on to a row typed below and to an inserted row [cap:SH-30]', () => {
  const book = orders(),
    total = '=[@Qty]*[@Price]'
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!D2', values: [[total], [total]] }]))
  expect(read(book, 'Sheet1!G1')).toEqual([[26]])
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A4', values: [['Oil', 7, 10]] }]))
  expect(formulas(book, 'Sheet1!D4')).toEqual([[total]])
  expect(read(book, 'Sheet1!G1')).toEqual([[96]])
  done(book.edit([{ edit: 'insertRows', before: 'Sheet1!3:3', count: 1 }]))
  expect(formulas(book, 'Sheet1!D3')).toEqual([[total]])
  const copy = done(workbooks.importOffice(done(book.exportOffice()).bytes, 'Orders.xlsx', author()))
  done(copy.edit([{ edit: 'setCells', at: 'Sheet1!A6', values: [['Salt', 2, 1.5]] }]))
  expect(read(copy, 'Sheet1!D6')).toEqual([[3]])
  for (let i = 0; i < 3; i++) done(book.undo())
  expect(formulas(book, 'Sheet1!D2:D4')).toEqual([[null], [null], [null]])
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A4', values: [['Oil', 7, 10]] }]))
  expect(formulas(book, 'Sheet1!D4')).toEqual([[null]])
  copy.dispose()
  book.dispose()
})

it('S11 remembers a filled column and a table made over formulas, and leaves an uneven column alone [cap:SH-30]', () => {
  const filled = orders()
  done(filled.edit([{ edit: 'setCells', at: 'Sheet1!D2', values: [['=B2*C2']] }]))
  done(filled.edit([{ edit: 'fillCells', range: 'Sheet1!D2:D3', direction: 'down' }]))
  done(filled.edit([{ edit: 'setCells', at: 'Sheet1!A4', values: [['Oil', 7, 10]] }]))
  expect(formulas(filled, 'Sheet1!D4')).toEqual([['=B4*C4']])
  done(filled.edit([{ edit: 'setCells', at: 'Sheet1!D3', values: [[99]] }]))
  done(filled.edit([{ edit: 'setCells', at: 'Sheet1!A5', values: [['Salt', 2, 1.5]] }]))
  expect(read(filled, 'Sheet1!D2:D5')).toEqual([[6], [99], [70], [3]])
  const made = workbooks.create('Made', author())
  done(
    made.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Qty', 'Double', 'Uneven'],
          [3, '=A2*2', '=A2+1'],
          [5, '=A3*2', '=A3+2'],
        ],
      },
      { edit: 'setTable', range: 'Sheet1!A1:C3', name: 'Doubles' },
      { edit: 'setCells', at: 'Sheet1!A4', values: [[9]] },
    ]),
  )
  expect(formulas(made, 'Sheet1!A4:C4')).toEqual([[null, '=A4*2', null]])
  for (const book of [filled, made]) book.dispose()
})
