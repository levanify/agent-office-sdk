import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks, type WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
it('S11 keeps a small sale between cancelling quarters in a filtered running total [cap:SH-51]', () => {
  const context = shelfContext()
  const host = { context: () => context }
  const book = workbooks.create('Returns', host)
  const at = 'Sheet1!F2'
  const pivot: WorkbookEdit = {
    edit: 'setPivot',
    at,
    source: 'Sheet1!A1:D5',
    rows: 'Team',
    columns: 'Quarter',
    values: 'Sales',
    aggregate: 'sum',
    showAs: 'runningTotal',
    filter: { field: 'Open', members: [true] },
  }
  try {
    accepted(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Team', 'Quarter', 'Sales', 'Open'],
            ['A', 'Q1', 1e16, true],
            ['A', 'Q2', 1, true],
            ['A', 'Q2', 40, false],
            ['A', 'Q3', -1e16, true],
          ],
        },
        pivot,
      ]),
    )
    const values = () =>
      accepted(accepted(book.range('Sheet1!I4:J5')).read()).cells.map((line) => line.map((cell) => cell.value))
    expect(values()).toEqual([
      [1, 1],
      [1, 1],
    ])
    expect(accepted(book.pivotRows('Sheet1!I4')).rows.map(({ place }) => place)).toEqual([
      'Sheet1!C2',
      'Sheet1!C3',
      'Sheet1!C5',
    ])
    expect(book.edit([{ edit: 'setPivot', at, aggregate: 'average' }])).toHaveProperty('refused', 'invalid')
    expect(book.revision).toBe(1)
    const saved = accepted(book.save())
    const copy = workbooks.open(saved, host)
    try {
      expect(accepted(copy.pivots())).toMatchObject([{ at, showAs: 'runningTotal', state: 'current' }])
      expect(accepted(accepted(copy.range('Sheet1!I4')).read()).cells[0]?.[0]?.value).toBe(1)
      expect(copy.exportOffice()).toHaveProperty('refused', 'unsupported')
      const plain = accepted(workbooks.importOffice(accepted(copy.exportOffice('numbers')).bytes, 'Running.xlsx', host))
      try {
        expect(accepted(accepted(plain.range('Sheet1!I4')).read()).cells[0]?.[0]?.value).toBe(1)
        expect(accepted(plain.pivots())).toEqual([])
      } finally {
        plain.dispose()
      }
    } finally {
      copy.dispose()
    }
    accepted(book.edit([{ edit: 'setPivot', at, showAs: 'value' }]))
    expect(values()).toEqual([
      [-1e16, 1],
      [-1e16, 1],
    ])
    accepted(book.undo())
    expect(values()).toEqual([
      [1, 1],
      [1, 1],
    ])
    accepted(book.redo())
    expect(values()).toEqual([
      [-1e16, 1],
      [-1e16, 1],
    ])
  } finally {
    book.dispose()
  }
})
