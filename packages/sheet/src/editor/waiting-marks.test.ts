import { atOnce } from '@office/draw/editor'
import { expect, it } from 'vitest'
import { writeCell, writtenWorkbook } from '../calculator/written-workbook.ts'
import { columnLetters, readSpot } from '../model/address.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { WaitingCells } from './waiting-cells.ts'
import { Uses, keysOfNumber, numberOfCell } from './waiting-marks.ts'

function cellNumber(book: Workbook, sheet: string, address: string): { readonly sheet: NonNullable<ReturnType<Workbook['sheetNamed']>>['id']; readonly cell: number } {
  const on = book.sheetNamed(sheet), box = readSpot(address)?.box, row = box === undefined ? undefined : on?.rows.keyAt(box.fromRow), column = box === undefined ? undefined : on?.columns.keyAt(box.fromColumn)
  if (on === undefined || row === undefined || column === undefined) throw new Error(address)
  return { sheet: on.id, cell: numberOfCell(row, column) }
}
function dependOn(uses: Uses, book: Workbook, sheet: string, address: string): readonly string[] {
  return [...atOnce(uses.after(book, [cellNumber(book, sheet, address)]))].flatMap(([id, cells]) => [...cells].map((n) => {
    const on = book.sheet(id), { row, column } = keysOfNumber(n)
    return `${on?.name ?? ''}!${columnLetters(on?.columns.positionOf(column) ?? 0)}${on?.rows.positionOf(row) ?? 0}`
  })).sort((a, b) => (a < b ? -1 : 1))
}
it('N02 finds every formula that waits for a changed cell, through other formulas, ranges, whole columns and other sheets', () => {
  const book = writtenWorkbook({ sheets: { One: { A1: 1, A2: '=A1+1', B5: '=SUM(A1:A3)', C1: '=SUM(B:B)', D1: '=Two!A1', F1: '=E1' }, Two: { A1: '=One!C1*2', B1: '=SUM(One!A300:A900)' } } }), uses = new Uses()
  expect(atOnce(uses.scan(book))).toEqual({ unsure: 7, formulas: 7 })
  expect(dependOn(uses, book, 'One', 'A1')).toEqual(['One!A2', 'One!B5', 'One!C1', 'One!D1', 'Two!A1'])
  expect(dependOn(uses, book, 'One', 'A600')).toEqual(['Two!B1'])
  expect(dependOn(uses, book, 'One', 'A4')).toEqual([])
  expect(dependOn(uses, book, 'One', 'E1')).toEqual(['One!F1'])
})
it('N02 follows a formula that was changed or removed since', () => {
  const book = writtenWorkbook({ sheets: { One: { A1: 1, B1: '=A1', C1: '=SUM(A1:A9)' } } }), uses = new Uses()
  atOnce(uses.scan(book))
  writeCell(book, 'One', 'B1', '=D1')
  writeCell(book, 'One', 'C1', undefined)
  atOnce(uses.scan(book))
  expect(dependOn(uses, book, 'One', 'A1')).toEqual([])
  expect(dependOn(uses, book, 'One', 'D1')).toEqual(['One!B1'])
})
it('N02 ends when formulas go round in a circle', () => {
  const book = writtenWorkbook({ sheets: { One: { A1: '=B1', B1: '=A1' } } }), uses = new Uses()
  atOnce(uses.scan(book))
  expect(dependOn(uses, book, 'One', 'A1')).toEqual(['One!A1', 'One!B1'])
})
it('N02 knows what waits for a row that is taken out before the whole file was read', () => {
  const book = writtenWorkbook({ sheets: { One: { A2: 1, B5: '=SUM(A1:A3)', C1: '=B5' } } }), waits = new WaitingCells(() => undefined).before(book, [{ edit: 'deleteRows', rows: 'One!2:2' }])
  expect([...waits?.values() ?? []].map((cells) => cells.size)).toEqual([2])
})
