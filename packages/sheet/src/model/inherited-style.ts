import type { ColumnKey, RowKey } from './ids.ts'
import type { SheetReader } from './workbook.ts'

export const inheritedStyle = (sheet: Pick<SheetReader, 'rowSizes' | 'columnSizes'>, row: RowKey, column: ColumnKey): number => sheet.rowSizes.get(row)?.style ?? sheet.columnSizes.get(column)?.style ?? 0
