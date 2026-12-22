import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks, type WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

it('S11 keeps blank and literal blank pivot members distinct through protected refresh and reopen [cap:SH-49] [cap:CMD-SPREADSHEET-SET-PIVOT]', () => {
  const context = shelfContext()
  const host = { context: () => context }
  const sheet = workbooks.create('Regional sales', host)
  const at = 'Sheet1!G2'
  const choice: WorkbookEdit = {
    edit: 'setPivot',
    at,
    source: 'Sheet1!A1:D7',
    rows: 'Team',
    columns: 'Quarter',
    values: 'Sales',
    aggregate: 'sum',
  }
  try {
    accepted(
      sheet.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Channel', 'Sales', 'Team', 'Quarter'],
            ['Open', 12, null, 'Q1'],
            ['Open', 3, null, 'Q1'],
            ['Open', 8, 'North', 'Q2'],
            ['Closed', 100, 'South', 'Q3'],
            ['Closed', 80, '(blank)', 'Q1'],
            ['Open', 2, 'North', 'Q1'],
          ],
        },
        { edit: 'setCells', at: 'Sheet1!K2', values: [[91]] },
      ]),
    )
    const read = (address: string) =>
      accepted(accepted(sheet.range(address)).read()).cells.map((line) => line.map((c) => c.value ?? null))
    expect(sheet.edit([choice])).toHaveProperty('refused', 'in_the_way')
    expect(sheet.revision).toBe(1)
    const filter = { field: 'Channel', members: ['Open'] }
    const change = { ...choice, filter }
    expect(accepted(sheet.editAt(1, [change])).revision).toBe(2)
    const cells = [
      ['sum of Sales', 'Quarter', null, null],
      ['Team', 'Q1', 'Q2', 'Grand Total'],
      ['North', 2, 8, 10],
      ['(blank)', 15, null, 15],
      ['Grand Total', 17, 8, 25],
    ]
    expect(read('Sheet1!G2:J6')).toEqual(cells)
    expect(accepted(sheet.pivotRows('Sheet1!H5')).rows.map(({ place }) => place)).toEqual(['Sheet1!B2', 'Sheet1!B3'])
    const saved = accepted(sheet.save())
    expect(sheet.editAt(1, [change])).toHaveProperty('refused', 'changed_since')
    expect(sheet.edit([{ edit: 'setCells', at: 'Sheet1!J6', values: [[50]] }])).toHaveProperty('refused', 'pivot')
    expect(sheet.edit([{ edit: 'setPivot', at, filter: { field: 'Channel', members: [] } }])).toHaveProperty(
      'refused',
      'invalid',
    )
    expect(sheet.save()).toEqual(saved)
    expect(sheet.exportOffice('full')).toHaveProperty('refused', 'unsupported')
    const numbers = accepted(workbooks.importOffice(accepted(sheet.exportOffice('numbers')).bytes, 'Open.xlsx', host))
    try {
      const output = accepted(accepted(numbers.range('Sheet1!G2:J6')).read())
      expect(output.cells.map((line) => line.map((cell) => cell.value ?? null))).toEqual(cells)
      expect(accepted(numbers.pivots())).toEqual([])
    } finally {
      numbers.dispose()
    }
    const again = workbooks.open(saved, host)
    try {
      expect(accepted(again.pivots())).toMatchObject([{ at, filter, state: 'current' }])
      expect(accepted(again.pivotRows('Sheet1!H5')).total).toBe(2)
    } finally {
      again.dispose()
    }
    accepted(sheet.edit([{ edit: 'setPivot', at, filter: { field: 'Team', members: ['(blank)'] } }]))
    expect(read('Sheet1!H4')).toEqual([[80]])
    expect(accepted(sheet.pivotRows('Sheet1!H4')).rows.map(({ place }) => place)).toEqual(['Sheet1!B6'])
    accepted(sheet.edit([{ edit: 'setPivot', at, filter: { field: 'Team', members: [null] } }]))
    expect(read('Sheet1!H4')).toEqual([[15]])
    accepted(sheet.undo())
    expect(read('Sheet1!H4')).toEqual([[80]])
    accepted(sheet.redo())
    expect(read('Sheet1!H4')).toEqual([[15]])
    accepted(sheet.edit([{ edit: 'setCells', at: 'Sheet1!B3', values: [[9]] }]))
    expect(accepted(sheet.pivots())[0]?.state).toBe('stale')
    expect(sheet.pivotRows('Sheet1!H4')).toHaveProperty('refused', 'unconfirmed')
    accepted(sheet.edit([{ edit: 'setPivot', at }]))
    expect(read('Sheet1!H4')).toEqual([[21]])
    expect(read('Sheet1!K2')).toEqual([[91]])
  } finally {
    sheet.dispose()
  }
})
