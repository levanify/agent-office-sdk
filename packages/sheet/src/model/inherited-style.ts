import type { ColumnKey, RowKey } from './ids.ts'
import type { SheetReader, WorkbookReader } from './workbook.ts'

export const inheritedStyle = (sheet: Pick<SheetReader, 'rowSizes' | 'columnSizes'>, row: RowKey, column: ColumnKey): number => sheet.rowSizes.get(row)?.style ?? sheet.columnSizes.get(column)?.style ?? 0
export const lockedCell = (book: WorkbookReader, sheet: SheetReader, row: RowKey, column: ColumnKey): boolean => book.style(sheet.cell(row, column)?.style ?? inheritedStyle(sheet, row, column)).locked
