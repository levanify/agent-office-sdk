import type { WorkbookReader, SheetReader } from '../model/workbook.ts'
import { calculatorOf } from './calculate.ts'
import { blockedAt } from './room.ts'

export function spillBlocker(
  book: WorkbookReader,
  sheet: SheetReader,
  at: { readonly row: number; readonly column: number },
): string | undefined {
  const calculator = calculatorOf(book)
  const row = sheet.rows.keyAt(at.row),
    column = sheet.columns.keyAt(at.column)
  if (!calculator || row === undefined || column === undefined) return undefined
  const size = calculator.blockedSize({ sheet: sheet.id, row, column })
  if (!size) return undefined
  const cells = calculator.workings.cells
  const node = cells.keyed(sheet.id, row, column, false)
  return node === undefined ? undefined : blockedAt(cells, node, size)
}
