import type { CellReply } from '@office/core'
import type { WorkbookReader, SheetReader } from '../model/workbook.ts'
import { calculatorOf } from './calculate.ts'
export function iterationAt(
  book: WorkbookReader,
  sheet: SheetReader,
  at: { readonly row: number; readonly column: number },
): CellReply['iteration'] {
  if (!book.calculation.loops) return undefined
  const row = sheet.rows.keyAt(at.row),
    column = sheet.columns.keyAt(at.column)
  if (row === undefined || column === undefined) return undefined
  const cell = sheet.cell(row, column)
  if (
    cell?.formula === undefined ||
    cell.result?.state !== 'calculated' ||
    (sheet.parts.protection !== null && book.style(cell.style).hidden)
  )
    return undefined
  return calculatorOf(book)?.workings.cells.keyed(sheet.id, row, column, false)?.iteration
}
