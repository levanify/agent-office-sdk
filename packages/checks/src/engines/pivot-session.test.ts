import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const budget = () => {
  let count = 0
  const host = { context: () => ({ now: '2026-12-19T00:00:00.000Z', author: 'owner', ids: { next: () => 'row' + ++count }, linked: () => undefined, upload: () => undefined }) }
  const book = workbooks.create('Budget', host)
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Region', 'Quarter', 'Sales'], ['West', 'Q2', 5], ['East', 'Q1', 7], ['East', 'Q1', 9], [null, 'Q2', 8]] }]))
  value(book.edit([{ edit: 'setTable', name: 'Data', range: 'Sheet1!A1:C5' }, { edit: 'addSheet', name: 'Summary' }]))
  return { book, host }
}
const pivot = { edit: 'setPivot', at: 'Summary!B2', source: 'Data', rows: 'Region', columns: 'Quarter', values: 'Sales', aggregate: 'sum' } as const
it('S11 S02 groups duplicate and blank keys, refreshes across row insertion and heading rename, then undoes and reopens', () => {
  const { book, host } = budget()
  value(book.edit([pivot]))
  const target = value(book.range('Summary!B2:E6'))
  const amounts = () => value(target.read()).cells.map((row) => row.map((cell) => cell.state === 'empty' ? null : cell.value))
  const first = [['Region', 'Q1', 'Q2', 'Grand Total'], ['East', 16, null, 16], ['West', null, 5, 5], ['(blank)', null, 8, 8], ['Grand Total', 16, 13, 29]]
  expect(amounts()).toEqual(first)
  expect(book.edit([{ edit: 'setCells', at: 'Summary!C3', values: [[77]] }])).toMatchObject({ refused: 'pivot' })
  value(book.edit([{ edit: 'insertRows', before: 'Sheet1!3', values: [['West', 'Q1', 11]] }]))
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Area']] }, { edit: 'setCells', at: 'Sheet1!C2', values: [[12]] }]))
  value(book.edit([{ edit: 'setPivot', at: pivot.at }]))
  expect(amounts()).toEqual([['Area', 'Q1', 'Q2', 'Grand Total'], ['East', 16, null, 16], ['West', 11, 12, 23], ['(blank)', null, 8, 8], ['Grand Total', 27, 20, 47]])
  const again = workbooks.open(value(book.save()), host)
  value(book.undo())
  expect(amounts()).toEqual(first)
  value(again.edit([{ edit: 'setPivot', at: pivot.at, remove: true }]))
  expect(value(value(again.range('Summary!E6')).read()).cells[0]?.[0]).toEqual({ state: 'empty' })
  value(again.undo())
  expect(value(value(again.range('Summary!E6')).read()).cells[0]?.[0]?.value).toBe(47)
  book.dispose()
  again.dispose()
})
it('S11 S05 preserves adjacent user content on creation and growing refresh', () => {
  const { book } = budget()
  value(book.edit([{ edit: 'setCells', at: 'Summary!E6', values: [[99]] }]))
  expect(book.edit([pivot])).toMatchObject({ refused: 'in_the_way' })
  value(book.undo())
  value(book.edit([pivot]))
  value(book.edit([{ edit: 'setCells', at: 'Summary!C7', values: [[99]] }, { edit: 'setCells', at: 'Sheet1!A6', values: [['North', 'Q2', 4]] }]))
  expect(book.edit([{ edit: 'setPivot', at: pivot.at }])).toMatchObject({ refused: 'in_the_way' })
  expect(value(value(book.range('Summary!C7')).read()).cells[0]?.[0]?.value).toBe(99)
  book.dispose()
})
