import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

it('S09 reopens a workbook with separate local names, tables and chart data after a copied tab moves [cap:SH-01]', () => {
  const host = { context: shelfContext }
  const source = workbooks.create('Annual', host)
  accepted(
    source.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Region', 'Sales'],
          ['East', 10],
          ['West', 20],
        ],
      },
      { edit: 'setTable', name: 'Sales', range: 'Sheet1!A1:B3' },
      { edit: 'setName', sheet: 'Sheet1', name: 'Figures', means: 'Sheet1!B2:B3' },
      { edit: 'setCells', at: 'Sheet1!D1', values: [['=SUM(Figures)', '=SUM(Sales[Sales])']] },
      { edit: 'addChart', name: 'Trend', on: 'Sheet1!G1', kind: 'column', data: { range: 'Sheet1!A1:B3' } },
    ]),
  )
  const book = accepted(workbooks.importOffice(accepted(source.exportOffice()).bytes, 'Annual.xlsx', host))
  accepted(book.edit([{ edit: 'copySheet', sheet: 'Sheet1', name: 'Plan' }]))
  accepted(book.edit([{ edit: 'moveSheet', sheet: 'Plan', position: 1 }]))
  accepted(book.edit([{ edit: 'setCells', at: 'Plan!A2', values: [['North', 50]] }]))
  const native = workbooks.open(accepted(book.save()), host)
  const xlsx = accepted(workbooks.importOffice(accepted(native.exportOffice()).bytes, 'Plan.xlsx', host))
  for (const view of [book, native, xlsx]) {
    const outline = accepted(view.outline()).outline
    expect(outline[0]?.place).toBe('Plan')
    const tables = outline.filter((r) => r.title.startsWith('Table '))
    expect(tables.map((r) => r.place)).toEqual(['Plan!A1:B3', 'Sheet1!A1:B3'])
    expect(new Set(tables.map((r) => r.id)).size).toBe(2)
    const chart = (sheet: string) => accepted(view.outline(sheet + '!Trend')).outline[0]
    expect(chart('Plan')?.id).not.toBe(chart('Sheet1')?.id)
    expect(chart('Plan')?.title).toContain('North')
    expect(chart('Plan')?.title).not.toContain('East')
    expect(chart('Sheet1')?.title).toContain('East')
    expect(chart('Sheet1')?.title).not.toContain('North')
    expect(accepted(accepted(view.range('Plan!D1:E1')).read()).cells).toMatchObject([[{ value: 70 }, { value: 70 }]])
    expect(accepted(accepted(view.range('Sheet1!D1:E1')).read()).cells).toMatchObject([[{ value: 30 }, { value: 30 }]])
  }
})
