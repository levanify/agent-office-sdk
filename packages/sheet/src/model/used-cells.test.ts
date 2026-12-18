import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { columnKey, rowKey } from './ids.ts'
import type { SheetReader } from './workbook.ts'

const counted = (sheet: SheetReader): { readonly rows: number; readonly columns: number } => {
  const all = [...sheet.filledRows].flatMap(([row, cells]) => [...cells.keys()].map((column) => [sheet.rows.positionOf(row) ?? 0, sheet.columns.positionOf(column) ?? 0] as const))
  return { rows: Math.max(0, ...all.map(([row]) => row)), columns: Math.max(0, ...all.map(([, column]) => column)) }
}
it('S05 R03 knows how far a sheet is filled after every kind of change, without counting anew', () => {
  for (let seed = 1; seed <= 30; seed++) {
    let at = seed
    const random = (below: number): number => { at = (at * 1_103_515_245 + 12_345) % 2_147_483_648; return (at >> 8) % below }
    const book = writtenWorkbook({ sheets: { One: { B2: 1, D9: 2 } } }), [sheet] = book.sheets, cell = { typed: 1, rich: undefined, formula: undefined, result: undefined, spilledFrom: undefined, style: 0 }
    if (sheet === undefined) throw new Error('No sheet')
    for (let step = 0; step < 200; step++) {
      const what = random(10), row = sheet.rows.keyAt(1 + random(14)) ?? rowKey(1), column = sheet.columns.keyAt(1 + random(9)) ?? columnKey(1)
      if (what < 4) book.putCell(sheet.id, row, column, cell)
      else if (what < 8) book.putCell(sheet.id, row, column, undefined)
      else if (what === 8) book.insertRows(sheet.id, row, [{ first: rowKey(2_000_000 + step), count: rowKey(1) }])
      else book.removeRows(sheet.id, [{ first: row, count: rowKey(1) }], [{ first: rowKey(3_000_000 + step), count: rowKey(1) }], false)
      expect(sheet.used, `${seed} ${step}`).toEqual(counted(sheet))
    }
  }
})
