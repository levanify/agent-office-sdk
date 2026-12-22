import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
it('S09 detaches a copied table from an external filter owner and keeps the active selection [cap:SH-01]', () => {
  const host = { context: shelfContext }
  const book = workbooks.create('Budget', host)
  const filter = { field: 'Region', members: ['East'] }
  const pivot = { edit: 'setPivot', source: 'Deals', rows: 'Region', columns: 'Quarter', values: 'Sales' } as const
  accepted(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Region', 'Quarter', 'Sales'],
          ['East', 'Q1', 10],
          ['East', 'Q2', 11],
          ['West', 'Q2', 20],
        ],
      },
      { edit: 'setTable', name: 'Deals', range: 'Sheet1!A1:C4' },
      { edit: 'addSheet', name: 'View' },
    ]),
  )
  accepted(book.edit([{ ...pivot, at: 'View!F1', filter }]))
  accepted(book.edit([{ ...pivot, at: 'Sheet1!F1', filtersFrom: 'View!F1' }]))
  const report = (at: string) => accepted(book.pivots()).find((r) => r.at === at)
  expect(report('Sheet1!F1')).toMatchObject({ source: 'Deals', filtersFrom: 'View!F1', filter, state: 'current' })
  accepted(book.edit([{ edit: 'copySheet', sheet: 'Sheet1', name: 'Plan' }]))
  expect(report('Plan!F1')?.filtersFrom).toBeUndefined()
  expect(report('Plan!F1')).toMatchObject({ source: 'Deals2', filter, state: 'current' })
  accepted(book.edit([{ edit: 'setPivot', at: 'View!F1', filter: null }]))
  expect(report('Sheet1!F1')?.filter).toBeUndefined()
  expect(report('Plan!F1')?.filter).toEqual(filter)
  const opened = workbooks.open(accepted(book.save()), host)
  expect(accepted(opened.pivots()).find((r) => r.at === 'Plan!F1')).toMatchObject({
    source: 'Deals2',
    filter,
    state: 'current',
  })
})
