import { atOnce } from '@office/draw/editor'
import { expect, it } from 'vitest'
import { writeCell, writtenWorkbook } from '../calculator/written-workbook.ts'
import { inputsOf, tracedUsers } from './tracing.ts'
import { Uses, numberOfCell } from './waiting-marks.ts'

it('N01 names the cells that a formula uses and those that use it, with what they show now', () => {
  const book = writtenWorkbook({ sheets: { Plan: { A1: 'Bottles', B1: 10, A2: 'Price', B2: 2, A3: 'Revenue', B3: { formula: '=B1*B2', saved: 20 }, B4: { formula: '=SUM(B1:B3)', saved: 32 } }, Other: { A1: { formula: '=Plan!B3', saved: 20 } } } }), [plan] = book.sheets
  if (plan === undefined) throw new Error('No sheet')
  const at = { row: 3, column: 2 }, uses = new Uses(), row = plan.rows.keyAt(3), column = plan.columns.keyAt(2)
  if (row === undefined || column === undefined) throw new Error('No cell')
  atOnce(uses.scan(book))
  expect(inputsOf(book, plan, at).map(({ address, shown, label }) => ({ address, shown, label }))).toEqual([{ address: 'B1', shown: '10', label: 'Bottles' }, { address: 'B2', shown: '2', label: 'Price' }])
  const users = atOnce(uses.direct(book, { sheet: plan.id, cell: numberOfCell(row, column) })), shown = (): readonly string[] => tracedUsers(book, plan.id, users).map((t) => `${t.address} ${t.shown}`)
  expect(shown()).toEqual(['B4 32', 'Other!A1 20'])
  writeCell(book, 'Other', 'A1', 7)
  expect(shown()).toEqual(['B4 32', 'Other!A1 7'])
})
