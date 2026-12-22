import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { OfficePackage, checkPackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { at, expression, pivot, report, values } from './pivot-profit.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}

it('S11 L05 rebuilds every subtotal and source row before sorting by the calculated value [cap:SH-54] [cap:CMD-SPREADSHEET-SET-PIVOT]', () => {
  const context = shelfContext(),
    host = { context: () => context }
  const book = workbooks.create('Margins', host)
  try {
    const change = { edit: 'setPivot', at } as const
    const rows = (current: typeof book) =>
      accepted(accepted(current.range('Sheet1!G4:I6')).read()).cells.map((row) => row.map((cell) => cell.value))
    accepted(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A1', values },
        { ...pivot, expression, rowOrder: 'largest' },
      ]),
    )
    expect(rows(book)).toEqual(report('group'))
    const row = { ...expression, scope: 'row' } as const
    accepted(book.edit([{ ...change, expression: row }]))
    expect(rows(book)).toEqual(report('row'))
    const shift = { ...expression, formula: '[Cost]/[Sales]' }
    accepted(book.edit([{ ...change, expression: shift }]))
    const reverse = report('group').map((line) => line.map((margin) => 1 - margin))
    expect(rows(book)).toEqual([reverse[1], reverse[0], reverse[2]])
    expect(accepted(book.pivotRows('Sheet1!G4')).rows.map((item) => item.place)).toEqual(['Sheet1!D4', 'Sheet1!D5'])
    accepted(book.undo())
    expect(rows(book)).toEqual(report('row'))
    accepted(book.redo())
    expect(rows(book)).toEqual([reverse[1], reverse[0], reverse[2]])
    accepted(book.edit([{ ...change, expression: { ...expression, formula: '[Sales]-[Cost]' } }]))
    const current = report('amount')
    expect(rows(book)).toEqual(current)
    for (const formula of ['[Margin]', '=[MARGIN]+[Sales]', '[Missing]', '[Sales]+', '[Sales]+SUM(B1:B2)', '1']) {
      expect(
        book.edit([
          { ...change, expression: row },
          { ...change, expression: { ...expression, formula } },
        ]),
      ).toMatchObject({ refused: 'invalid' })
      expect(rows(book)).toEqual(current)
    }
    const copy = workbooks.open(accepted(book.save()), host)
    try {
      expect(rows(copy)).toEqual(current)
      expect(copy.exportOffice()).toMatchObject({ refused: 'unsupported' })
      const bytes = accepted(copy.exportOffice('numbers')).bytes
      expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
      const fixed = accepted(workbooks.importOffice(bytes, 'Amount.xlsx', host))
      try {
        expect(rows(fixed)).toEqual(current)
      } finally {
        fixed.dispose()
      }
      accepted(copy.edit([{ edit: 'setCells', at: 'Sheet1!D1', values: [['Expense']] }, change]))
      expect(accepted(copy.pivots())[0]?.expression?.formula).toContain('[Expense]')
      expect(rows(copy)).toEqual(current)
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
