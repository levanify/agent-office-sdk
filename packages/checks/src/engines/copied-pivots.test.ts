import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

const host = { context: shelfContext }
function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const pivot = {
  edit: 'setPivot',
  source: 'Deals',
  at: 'Sheet1!F1',
  rows: 'Region',
  columns: 'Quarter',
  values: 'Sales',
} as const
function imported() {
  const source = workbooks.create('Sales', host)
  accepted(
    source.edit([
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
      { edit: 'setName', sheet: 'Sheet1', name: 'SalesFigures', means: 'Sheet1!C2:C4' },
      { edit: 'setCells', at: 'Sheet1!E1', values: [['=SUM(SalesFigures)']] },
    ]),
  )
  return accepted(workbooks.importOffice(accepted(source.exportOffice()).bytes, 'Sales.xlsx', host))
}
it('S09 copies a local report, filter link and chart without retaining control of the originals [cap:SH-01]', () => {
  const book = imported()
  accepted(book.edit([pivot]))
  accepted(
    book.edit([{ edit: 'addChart', name: 'Trend', on: 'Sheet1!F9', kind: 'column', data: { range: 'Sheet1!F2:H3' } }]),
  )
  accepted(book.edit([{ edit: 'setPivot', at: 'Sheet1!F1', chart: 'Sheet1!Trend' }]))
  accepted(book.edit([{ ...pivot, at: 'Sheet1!K1', filtersFrom: 'Sheet1!F1', aggregate: 'count' }]))
  const outline = () => accepted(book.outline()).outline
  const title = (place: string) =>
    place.endsWith('!Trend')
      ? accepted(book.outline(place)).outline[0]?.title
      : outline().find((row) => row.place === place && row.title.startsWith('Pivot'))?.title
  expect(title('Sheet1!F1')).toContain('chart Sheet1!Trend')
  accepted(book.edit([{ edit: 'copySheet', sheet: 'Sheet1', name: 'Plan' }]))
  accepted(book.edit([{ edit: 'moveSheet', sheet: 'Plan', position: 1 }]))
  expect(title('Plan!F1')).toContain('chart Plan!Trend')
  expect(title('Plan!K1')).toContain('filters from Plan!F1')
  expect(title('Plan!F1')).toContain(' · Deals2 · ')
  const drawing = (name: string) => accepted(book.outline(name + '!Trend')).outline[0]?.id
  expect(drawing('Plan')).toBeDefined()
  expect(drawing('Plan')).not.toBe(drawing('Sheet1'))
  const total = (at: string) => accepted(accepted(book.range(at)).read()).cells[0]?.[0]?.value
  accepted(book.edit([{ edit: 'setCells', at: 'Plan!C2', values: [[30]] }]))
  accepted(book.edit([{ edit: 'setPivot', at: 'Plan!F1' }]))
  expect(['Sheet1!E1', 'Sheet1!I5', 'Plan!E1', 'Plan!I5'].map(total)).toEqual([41, 41, 61, 61])
  accepted(book.edit([{ edit: 'setPivot', at: 'Plan!F1', filter: { field: 'Region', members: ['East'] } }]))
  expect(title('Sheet1!Trend')).toContain('West')
  expect(title('Plan!Trend')).not.toContain('West')
  accepted(book.undo())
  expect(title('Plan!Trend')).toContain('West')
  accepted(book.redo())
  expect(title('Plan!Trend')).not.toContain('West')
  expect(title('Sheet1!Trend')).toContain('West')
})

it('S09 refreshes a copied range report from its own cells and keeps an external chart with the original [cap:SH-01]', () => {
  const book = imported()
  accepted(book.edit([{ edit: 'addSheet', name: 'Summary' }]))
  accepted(book.edit([{ ...pivot, source: 'Sheet1!A1:C4' }]))
  accepted(
    book.edit([{ edit: 'addChart', name: 'Trend', on: 'Summary!A1', kind: 'column', data: { range: 'Sheet1!F2:H3' } }]),
  )
  accepted(book.edit([{ edit: 'setPivot', at: 'Sheet1!F1', chart: 'Summary!Trend' }]))
  accepted(book.edit([{ edit: 'copySheet', sheet: 'Sheet1', name: 'Plan' }]))
  const reports = accepted(book.pivots())
  expect(reports.find((r) => r.at === 'Plan!F1')?.source).toBe('Plan!A1:C4')
  expect(reports.find((r) => r.at === 'Sheet1!F1')?.chart).toBe('Summary!Trend')
  expect(reports.find((r) => r.at === 'Plan!F1')?.chart).toBeUndefined()
  accepted(book.edit([{ edit: 'setCells', at: 'Plan!C2', values: [[30]] }]))
  accepted(book.edit([{ edit: 'setPivot', at: 'Plan!F1' }]))
  expect(accepted(accepted(book.range('Plan!I5')).read()).cells).toMatchObject([[{ value: 61 }]])
  expect(accepted(accepted(book.range('Sheet1!I5')).read()).cells).toMatchObject([[{ value: 41 }]])
})
