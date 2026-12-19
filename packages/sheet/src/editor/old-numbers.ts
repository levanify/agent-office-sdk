import { calculatorOf } from '../calculator/calculate.ts'
import type { Box } from '../model/address.ts'
import type { Cell } from '../model/cell.ts'
import { placeOfCell } from '../model/place.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { confirmResults } from './raw-edits.ts'
import type { SheetView } from './sheet-view.ts'
import { isInside, type Spot } from './states/choosing.ts'

export const isOld = (cell: Cell | undefined): boolean => cell?.formula !== undefined && (cell.result?.state === 'may_be_old' || cell.result?.state === 'out_of_date')

export function oldNumbersIn(book: WorkbookReader, sheet: SheetReader, boxes: readonly Box[]): readonly Spot[] {
  return (calculatorOf(book)?.onlyExcel() ?? []).flatMap((at) => {
    const row = at.sheet === sheet.id ? sheet.rows.positionOf(at.row) : undefined, column = sheet.columns.positionOf(at.column)
    return row === undefined || column === undefined || !boxes.some((box) => isInside(box, { row, column })) || !isOld(sheet.cell(at.row, at.column)) ? [] : [{ row, column }]
  })
}
export function saidToHold(book: WorkbookReader, sheet: SheetReader, { row, column }: Spot): readonly string[] {
  const r = sheet.rows.keyAt(row), c = sheet.columns.keyAt(column)
  if (r === undefined || c === undefined || sheet.cell(r, c)?.result?.state !== 'saved') return []
  const place: string = placeOfCell(sheet.id, r, c)
  return book.margin.sources.flatMap(({ at, note }) => (at === place && note !== undefined ? [note] : []))
}
export function mayHold(view: SheetView, boxes: readonly Box[]): readonly Spot[] {
  const { book, sheet, waiting } = view
  return oldNumbersIn(book, sheet, boxes).filter(({ row, column }) => { const r = sheet.rows.keyAt(row), c = sheet.columns.keyAt(column); return r !== undefined && c !== undefined && !waiting.isWaiting(sheet.id, r, c) })
}
export const letHold = (view: SheetView, ranges: readonly string[], since: number): void => { view.edit(ranges.map((range) => confirmResults(range)), ranges.length === 1 && ranges[0] !== undefined ? `Say that ${ranges[0]} still holds` : 'Say that old numbers still hold', { since }) }
