import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function sales(more: object) {
  const context = shelfContext(),
    host = { context: () => context },
    book = workbooks.create('Sales', host)
  accepted(
    book.edit([
      { edit: 'addSheet', name: 'Report' },
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Team', 'Quarter', 'Sales'],
          ['North', 'Q1', 8],
          ['South', 'Q1', 5],
          ['North', 'Q2', 3],
          ['West', 'Q2', 4],
        ],
      },
      { edit: 'setPivot', at: 'Report!A3', source: 'Sheet1!A1:C5', values: 'Sales', ...more },
    ]),
  )
  return { book, host }
}
const wide = { rows: ['Quarter', 'Team'] },
  narrow = { rows: 'Team', columns: 'Quarter' }

it('S11 saves shares and a filter on a row field as a pivot of Excel [cap:SH-49]', () => {
  for (const shape of [narrow, wide])
    for (const more of [
      { showAs: 'shareOfTotal' },
      { showAs: 'shareOfRow' },
      { showAs: 'shareOfColumn' },
      { filter: { field: 'Team', members: ['North', 'West'] } },
      { showAs: 'shareOfTotal', filter: { field: 'Team', members: ['South'] } },
    ]) {
      const { book } = sales({ ...shape, ...more })
      try {
        expect(accepted(book.exportOffice('full')).notes ?? []).toEqual([])
      } finally {
        book.dispose()
      }
    }
})
it('S11 opens its own saved pivot with a share and a filter again and refreshes it [cap:SH-49]', () => {
  const more = { showAs: 'shareOfTotal', filter: { field: 'Team', members: ['North', 'West'] } },
    { book, host } = sales({ ...narrow, ...more }),
    { bytes } = accepted(book.exportOffice('full'))
  book.dispose()
  const again = accepted(workbooks.importOffice(bytes, 'Sales.xlsx', host))
  try {
    accepted(
      again.edit([
        { edit: 'setCells', at: 'Sheet1!C2', values: [[13]] },
        { edit: 'setPivot', at: 'Report!A3' },
      ]),
    )
    const { cells } = accepted(accepted(again.range('Report!A5:D7')).read()),
      shown = cells.map((row) => row.map((cell) => (cell.state === 'empty' ? null : cell.value)))
    expect(shown).toEqual([
      ['North', 0.65, 0.15, 0.8],
      ['West', null, 0.2, 0.2],
      ['Grand Total', 0.65, 0.35, 1],
    ])
  } finally {
    again.dispose()
  }
})
it('S11 tells that a pivot shows old numbers after its source changed [cap:SH-49]', () => {
  const { book } = sales(narrow)
  try {
    accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!C2', values: [[80]] }]))
    expect(book.exportOffice('full')).toMatchObject({ refused: 'unconfirmed' })
    accepted(book.edit([{ edit: 'setPivot', at: 'Report!A3' }]))
    expect(accepted(book.exportOffice('full')).notes ?? []).toEqual([])
  } finally {
    book.dispose()
  }
})
