import { shownValue, type Scalar } from '../model/cell.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { readSpot } from '../model/address.ts'

export function valueIn(book: WorkbookReader, address: string): string | number | boolean | null | undefined {
  const spot = readSpot(address), sheet = spot?.sheet === undefined ? book.sheets[0] : book.sheetNamed(spot.sheet), row = sheet?.rows.keyAt(spot?.box?.fromRow ?? 1), column = sheet?.columns.keyAt(spot?.box?.fromColumn ?? 1)
  return sheet === undefined || row === undefined || column === undefined ? undefined : plain(shownValue(sheet.cell(row, column)))
}
const plain = (value: Scalar): string | number | boolean | null => (typeof value === 'object' && value !== null ? value.error : value)
