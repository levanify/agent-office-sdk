import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
function budget() {
  const book = workbooks.create('Sales', { context: shelfContext })
  accepted(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Region', 'Quarter', 'Sales'],
          ['West', 'Q1', 10],
          ['East', 'Q1', 20],
          ['North', 'Q2', 30],
        ],
      },
      { edit: 'addSheet', name: 'Summary' },
    ]),
  )
  return book
}
const split = { edit: 'moveAxes', range: 'Sheet1!3:3', before: 'Sheet1!7:7' } as const
function unchanged(book: ReturnType<typeof budget>) {
  const marker = () => accepted(accepted(book.range('Sheet1!D1')).read()).cells
  const revision = book.revision,
    before = marker()
  expect(book.edit([{ edit: 'setCells', at: 'Sheet1!D1', values: [['Pending']] }, split])).toHaveProperty(
    'refused',
    'would_split',
  )
  expect(book.revision).toBe(revision)
  expect(marker()).toEqual(before)
  expect(accepted(accepted(book.range('Sheet1!C3')).read()).cells[0]?.[0]?.value).toBe(20)
}
it('S04 refuses a row move that would drop a category from a chart on another sheet [cap:SH-02]', () => {
  const book = budget()
  accepted(
    book.edit([{ edit: 'addChart', kind: 'column', name: 'Trend', on: 'Summary!F1', data: { range: 'Sheet1!B1:C4' } }]),
  )
  const chart = () => accepted(book.outline('Summary!Trend'))
  const before = chart()
  unchanged(book)
  expect(chart()).toEqual(before)
})
it('S04 refuses a row move that would drop a value from a sparkline on another sheet [cap:SH-02]', () => {
  const book = budget()
  accepted(book.edit([{ edit: 'setSparkline', target: 'Summary!F1', source: 'Sheet1!C2:C4', kind: 'column' }]))
  unchanged(book)
  expect(accepted(book.objects('Summary!F1')).objects[0]?.cell?.sparkline?.source).toBe('Sheet1!C2:C4')
})
it('S04 refuses a row move that would drop a record from a pivot on another sheet [cap:SH-02]', () => {
  const book = budget()
  accepted(
    book.edit([
      {
        edit: 'setPivot',
        source: 'Sheet1!A1:C4',
        at: 'Summary!F1',
        rows: 'Region',
        columns: 'Quarter',
        values: 'Sales',
      },
    ]),
  )
  unchanged(book)
  expect(accepted(book.pivots())[0]?.state).toBe('current')
})
