import { Schema } from 'effect'
import { UserText } from '@office/core'
import { describe, expect, it } from 'vitest'
import type { WorkedWorkbook } from './worked-workbook.ts'
import { worked } from './worked-workbook.ts'

const asShown = { calculation: { precisionAsShown: true } } as const
function format(made: WorkedWorkbook, range: string, numberFormat: string): void {
  const found = made.book.find(`S!${range}`)
  if (found === undefined) throw new Error(`There is no ${range}`)
  const { sheet, box } = found,
    style = made.book.numberOfStyle({
      ...made.book.style(0),
      numberFormat: Schema.decodeUnknownSync(UserText)(numberFormat),
    })
  for (let r = box.fromRow; r <= box.toRow; r++)
    for (let c = box.fromColumn; c <= box.toColumn; c++) {
      const row = sheet.rows.keyAt(r),
        column = sheet.columns.keyAt(c),
        cell = row === undefined || column === undefined ? undefined : sheet.cell(row, column)
      if (row !== undefined && column !== undefined)
        made.book.putCell(sheet.id, row, column, {
          typed: null,
          rich: undefined,
          formula: undefined,
          result: undefined,
          spilledFrom: undefined,
          ...cell,
          style,
        })
    }
}
const rebuilt = (made: WorkedWorkbook): WorkedWorkbook => {
  made.book.putCalculation(made.book.calculation)
  made.settle()
  return made
}

describe('precision as shown', () => {
  it('N08 works everything out again when the number of digits shown changes', () => {
    const made = worked({ A1: 2.34567, B1: '=1.23456', C1: '=B1*1000', D1: '=A1*1000' }, asShown)
    format(made, 'A1:B1', '0.00')
    made.settle()
    expect(made.values('B1', 'C1', 'D1')).toEqual([1.23, 1230, 2350])
    format(made, 'A1:B1', '0.000')
    made.settle()
    expect(made.values('B1', 'C1', 'D1')).toEqual([1.235, 1235, 2346])
  })
  it('N08 rounds typed numbers and every cell of a spill', () => {
    const made = worked(
        {
          A1: 1.23456,
          B1: '=SEQUENCE(2,1,1.23456,1)',
          D1: '=A1*1000',
          E1: '=B1*1000',
          E2: '=B2*1000',
          F1: '=SUM(B1#)',
        },
        asShown,
      ),
      rounded = [1230, 1230, 2230, 3.46]
    format(made, 'A1:B2', '0.00')
    made.settle()
    expect(made.values('D1', 'E1', 'E2', 'F1')).toEqual(rounded)
    expect(rebuilt(made).values('D1', 'E1', 'E2', 'F1')).toEqual(rounded)
  })
  it('N08 rounds the results of a sensitivity table as each cell shows them', () => {
    const made = worked(
      {
        A1: 1,
        D1: '=A1/3',
        C2: 10,
        C3: 20,
        D2: { formula: '=TABLE(,A1)', kind: 'data_table', area: 'D2:D3' },
        E1: '=SUM(D2:D3)',
      },
      asShown,
    )
    format(made, 'D2:D3', '0.0')
    made.settle()
    expect(made.values('D2', 'D3', 'E1')).toEqual([3.3, 6.7, 10])
  })
})
