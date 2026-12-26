import { expect, it } from 'vitest'
import { shownValue } from '../model/cell.ts'
import { startCalculating } from './calculate.ts'
import { settleWorkbook } from './settle.ts'
import { writtenWorkbook, type WrittenCell } from './written-workbook.ts'

const table = (formula: string, area: string): WrittenCell => ({ formula, kind: 'data_table', area }),
  cells = {
    A1: '=A3*1',
    A2: 3,
    A3: '=H8+I7',
    C2: 7,
    D1: '=SUM(A1:A3)',
    H1: '=D1*2',
    G6: '=C2+A2',
    F2: 1,
    F3: 4,
    G2: '=C2',
    G1: '=A2+1',
    H6: 2,
    I6: 5,
    G7: 1,
    G8: 4,
    H7: table('=TABLE(A2,A1)', 'H7:I8'),
  }
it('N02 works out a formula that a table tries values in, from what that table shows [cap:SH-34]', () => {
  const book = writtenWorkbook({ sheets: { S: cells } })
  startCalculating(book)
  book.putCalculation(book.calculation)
  settleWorkbook(book, { now: '2026-12-19T11:00:00', fresh: 'no' })
  const shown = (address: string): unknown => {
    const place = book.find(`S!${address}`)
    return shownValue(place?.sheet.cell(place.area.fromRow, place.area.fromColumn))
  }
  expect(['H7', 'I7', 'H8', 'I8', 'A3', 'A1', 'D1', 'H1'].map(shown)).toEqual([9, 12, 9, 12, 21, 21, 45, 90])
})
