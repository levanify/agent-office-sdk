import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}

it('S11 S13 keeps the linked filters live in a snapshot and exports both selected results as numbers [cap:SH-52] [cap:CMD-SPREADSHEET-SET-PIVOT]', () => {
  const context = shelfContext()
  const host = { context: () => context }
  const book = workbooks.create('Orders', host)
  const at = 'Sheet1!F2',
    target = 'Sheet1!L2'
  const pivot = { edit: 'setPivot', at, source: 'Orders', rows: 'Team', columns: 'Period', values: 'Sales' } as const
  const filter = { field: 'Channel', members: ['Open'] }
  const values = [
    ['Team', 'Period', 'Sales', 'Channel'],
    ['West', 'Q1', 8, 'Open'],
    ['West', 'Q2', 5, 'Open'],
    ['East', 'Q1', 7, 'Closed'],
    ['East', 'Q2', 9, 'Closed'],
  ]
  const totals = (current: typeof book, first: number, last: number) =>
    [first, last].map(
      (n, i) => accepted(accepted(current.range((i === 0 ? 'Sheet1!I' : 'Sheet1!O') + n)).read()).cells[0]?.[0]?.value,
    )
  try {
    accepted(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A1', values },
        { edit: 'setTable', name: 'Orders', range: 'Sheet1!A1:D5' },
        { ...pivot, aggregate: 'count', filter },
        { ...pivot, at: target, filtersFrom: at },
      ]),
    )
    expect(totals(book, 5, 5)).toEqual([2, 13])
    expect(book.edit([{ edit: 'setPivot', at, filtersFrom: target }])).toMatchObject({ refused: 'invalid' })
    expect(book.edit([{ edit: 'setPivot', at, remove: true }])).toMatchObject({ refused: 'in_the_way' })
    expect(book.edit([{ edit: 'setPivot', at: target, filter: null }])).toMatchObject({ refused: 'invalid' })
    const copy = workbooks.open(accepted(book.save()), host)
    try {
      const reports = accepted(copy.pivots())
      expect(reports).toMatchObject([
        { at, filter, state: 'current' },
        { at: target, filter, filtersFrom: at, state: 'current' },
      ])
      expect(accepted(copy.pivotRows('Sheet1!O5')).rows.map((item) => item.place)).toEqual(['Sheet1!C2', 'Sheet1!C3'])
      expect(copy.exportOffice()).toMatchObject({ refused: 'unsupported' })
      const bytes = accepted(copy.exportOffice('numbers')).bytes
      const pack = OfficePackage.open(bytes)
      expect(checkPackage(pack)).toEqual([])
      expect(pack.paths.filter((name) => name.startsWith('xl/pivot') || name.startsWith('xl/slicer'))).toEqual([])
      const fixed = accepted(workbooks.importOffice(bytes, 'Fixed.xlsx', host))
      try {
        expect(accepted(fixed.pivots())).toEqual([])
        expect(totals(fixed, 5, 5)).toEqual([2, 13])
        accepted(copy.edit([{ edit: 'setPivot', at: target, filtersFrom: null }]))
        expect(totals(copy, 5, 6)).toEqual([2, 29])
        accepted(copy.edit([{ edit: 'setPivot', at, filter: { field: 'Channel', members: ['Closed'] } }]))
        expect(totals(copy, 5, 6)).toEqual([2, 29])
        accepted(copy.undo())
        accepted(copy.undo())
        expect(totals(copy, 5, 5)).toEqual([2, 13])
        accepted(copy.redo())
        expect(totals(copy, 5, 6)).toEqual([2, 29])
        expect(totals(fixed, 5, 5)).toEqual([2, 13])
      } finally {
        fixed.dispose()
      }
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
