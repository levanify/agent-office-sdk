import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}

it('S11 S13 carries a small filtered quarter through shared date controls and a calculated chart [cap:SH-49] [cap:SH-50] [cap:SH-52] [cap:SH-53] [cap:SH-54] [cap:SH-56]', () => {
  const context = shelfContext()
  const host = { context: () => context }
  const book = workbooks.create('Orders', host)
  const at = 'Sheet1!F2'
  const pivot = {
    edit: 'setPivot',
    at,
    source: 'Sheet1!A1:D6',
    rows: 'Team',
    columns: 'Date',
    values: 'Sales',
    columnDates: 'quarter',
  } as const
  const linked = 'Sheet1!K2'
  const dateWindow = { field: 'Date', from: '2024-01-01', through: '2024-12-31' }
  const filter = { field: 'Open', members: [true] }
  try {
    accepted(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Team', 'Date', 'Sales', 'Open'],
            ['A', 45292, 1e16, true],
            ['A', 45293, 1, true],
            ['A', 45294, -1e16, true],
            ['A', 45295, 6, false],
            ['B', 45658, 4, true],
          ],
        },
        { ...pivot, filter, dateWindow },
        { ...pivot, at: linked, filtersFrom: at, expression: { name: 'Double', scope: 'group', formula: '[Sales]*2' } },
      ]),
    )
    accepted(
      book.edit([
        {
          edit: 'addChart',
          name: 'Trend',
          on: 'Sheet1!F10',
          kind: 'column',
          title: 'Double',
          data: { range: 'Sheet1!K3:L4' },
        },
        { edit: 'setPivot', at: linked, chart: 'Sheet1!Trend' },
      ]),
    )
    const inspect = (current: typeof book, amount: number) => {
      const cell = (address: string) =>
        accepted(accepted(current.range('Sheet1!' + address)).read()).cells[0]?.[0]?.value
      const chart = accepted(current.outline('Sheet1!Trend')).outline[0]?.title
      expect([cell('G4'), cell('L4')]).toEqual([amount, 2 * amount])
      expect(chart).toContain('A | ' + String(2 * amount))
      expect(chart).not.toContain('Grand Total')
      return chart
    }
    const original = inspect(book, 1)
    expect(original).not.toContain('2025 Q1')
    expect(accepted(book.pivotRows('Sheet1!L4')).rows.map(({ place }) => place)).toEqual([
      'Sheet1!C2',
      'Sheet1!C3',
      'Sheet1!C4',
    ])
    accepted(book.edit([{ edit: 'setPivot', at, dateWindow: null }]))
    expect(inspect(book, 1)).toContain('2025 Q1')
    accepted(book.edit([{ edit: 'setPivot', at, filter: null }]))
    inspect(book, 7)
    const copy = workbooks.open(accepted(book.save()), host)
    try {
      inspect(copy, 7)
      expect(accepted(copy.pivots()).find((item) => item.at === linked)).toMatchObject({
        state: 'current',
        filtersFrom: at,
      })
    } finally {
      copy.dispose()
    }
    accepted(book.undo())
    inspect(book, 1)
    accepted(book.redo())
    inspect(book, 7)
  } finally {
    book.dispose()
  }
})
