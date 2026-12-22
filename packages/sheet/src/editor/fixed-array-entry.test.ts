import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { fixedArrayEntry } from './fixed-array-entry.ts'
import { oneCell, type Choice } from './states/choosing.ts'
it('N05 S10 prefills a complete fixed formula only for deliberate selections and visible formulas [cap:SH-41]', () => {
  const book = writtenWorkbook({
    sheets: {
      Sheet1: {
        A1: 2,
        C1: { kind: 'array', formula: '=A1:B2*2', area: 'C1:D2' },
        F1: { kind: 'array', formula: '=A1', area: 'F1' },
        G1: '=A1',
        H1: { kind: 'data_table', formula: '=A1', area: 'H1:I2' },
      },
    },
  })
  const [sheet] = book.sheets
  if (!sheet) throw new Error('No active sheet')
  const top = { row: 1, column: 3 },
    result = { row: 2, column: 4 }
  const open = (choice: Choice) => fixedArrayEntry(book, sheet, choice)
  const through = (row: number, column: number): Choice => ({
    active: top,
    current: 0,
    picks: [{ whole: 'cells', from: top, to: { row, column } }],
  })
  const entry = { range: 'C1:D2', formula: '=A1:B2*2' }
  expect(open(oneCell(result))).toEqual(entry)
  expect(open(through(2, 4))).toEqual(entry)
  expect(open(through(1, 4))).toBeUndefined()
  expect(open(through(3, 4))).toBeUndefined()
  expect(open({ ...oneCell(top), picks: [oneCell(top).picks[0], oneCell(result).picks[0]] })).toBeUndefined()
  expect(open(oneCell({ row: 1, column: 6 }))).toEqual({ range: 'F1', formula: '=A1' })
  for (const column of [7, 8, 9]) expect(open(oneCell({ row: 1, column }))).toBeUndefined()
  const first = book.find('Sheet1!C1')
  if (!first) throw new Error('No array owner')
  const { fromRow: row, fromColumn: column } = first.area
  const cell = sheet.cell(row, column)
  if (!cell) throw new Error('No array formula')
  const style = book.numberOfStyle({ ...book.style(cell.style), hidden: true })
  book.putCell(sheet.id, row, column, { ...cell, style })
  expect(open(oneCell(result))).toEqual(entry)
  book.putPart(sheet.id, 'protection', { allowed: [] })
  expect(open(oneCell(result))).toBeUndefined()
  expect(open(oneCell(top))).toBeUndefined()
})
